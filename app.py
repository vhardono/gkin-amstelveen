"""
GKIN Amstelveen Mededelingen Generator – Web App
Redeploy trigger
"""

import base64
import builtins
import json
import os
import shutil
import tempfile
import threading
import time
import traceback
import uuid
from datetime import datetime, timedelta
from typing import Dict, Optional
from flask import Flask, render_template, request, send_file, send_from_directory, jsonify, session, redirect, url_for, Response
from werkzeug.utils import secure_filename

import re
import requests as _requests
from bs4 import BeautifulSoup as _BS
import pandas as pd
import dropbox

from data_sources.dropbox_reader import DropboxExcelReader
from data_sources.scipio_scraper import ScipioScraper
from data_sources.preekroster_scraper import PreekrosterScraper
from data_sources.email_reader import OutlookCollecteReader, get_token_cache_json
from bulletin_generator import BulletinGenerator
from readonly_api import extract_api_token, is_valid_api_token, sanitize_row
from voorlees_generator import VoorleesGenerator, parse_meded_blocks, align_id_blocks

app = Flask(__name__)
from werkzeug.middleware.proxy_fix import ProxyFix
app.wsgi_app = ProxyFix(app.wsgi_app, x_proto=1, x_host=1)  # Fly terminates TLS; trust X-Forwarded-Proto
app.config['MAX_CONTENT_LENGTH'] = 10 * 1024 * 1024  # 10MB max upload
app.secret_key = os.environ.get('FLASK_SECRET_KEY', 'gkin-amstelveen-secret-2026')
SITE_PASSWORD = os.environ.get('SITE_PASSWORD', '')
LANDING_PASSWORD = os.environ.get('LANDING_PASSWORD', '')
IFRAME_TOKEN = os.environ.get('IFRAME_TOKEN', '')  # Token for iframe/SharePoint access

# Read-only API token for Muse reminders (checklist ticks + inserted
# mededelingen). Set MUSE_READONLY_API_TOKEN in the deployment
# environment; when unset, the read-only API is disabled.
MUSE_READONLY_API_TOKEN = os.environ.get('MUSE_READONLY_API_TOKEN', '')

# Microsoft Entra ID SSO (OIDC auth code flow)
MICROSOFT_CLIENT_ID = os.environ.get('MICROSOFT_CLIENT_ID', '')
MICROSOFT_TENANT_ID = os.environ.get('MICROSOFT_TENANT_ID', '')
MICROSOFT_CLIENT_SECRET = os.environ.get('MICROSOFT_CLIENT_SECRET', '')
MICROSOFT_SSO_ENABLED = bool(MICROSOFT_CLIENT_ID and MICROSOFT_TENANT_ID and MICROSOFT_CLIENT_SECRET)

# Optional Entra group restrictions (object IDs; empty = no restriction)
ENTRA_SITE_GROUP_ID = os.environ.get('ENTRA_SITE_GROUP_ID', '')          # e.g. GKIN Amstelveen team group
ENTRA_KERKENRAAD_GROUP_ID = os.environ.get('ENTRA_KERKENRAAD_GROUP_ID', '')  # e.g. AM-Kerkenraad group
KERKENRAAD_PATH_PREFIXES = ('/preekbevestiging', '/mededelingen', '/campaign')

# Configure session cookies for iframe compatibility
app.config['SESSION_COOKIE_SAMESITE'] = 'None'
app.config['SESSION_COOKIE_SECURE'] = True
app.config['PREFERRED_URL_SCHEME'] = 'https'  # Behind Fly proxy; needed for correct OAuth redirect_uri

# Allow embedding in iframes (for SharePoint integration)
@app.after_request
def add_security_headers(response):
    # Allow embedding from SharePoint and for testing
    response.headers.pop('X-Frame-Options', None)
    response.headers['Content-Security-Policy'] = "frame-ancestors 'self' https://gkinportal.sharepoint.com"
    return response

# ── Checklist SQLite storage ──────────────────────────────────────────────────
import sqlite3

def _checklist_db_path():
    """Use /data for Railway persistent volume, fallback to instance folder."""
    data_dir = '/data' if os.path.isdir('/data') else os.path.join(os.path.dirname(__file__), 'instance')
    os.makedirs(data_dir, exist_ok=True)
    return os.path.join(data_dir, 'checklist.db')

def _get_checklist_db():
    db = sqlite3.connect(_checklist_db_path())
    db.execute('''CREATE TABLE IF NOT EXISTS checklist_state (
        week_date TEXT NOT NULL,
        item_id   TEXT NOT NULL,
        checked   INTEGER NOT NULL DEFAULT 0,
        PRIMARY KEY (week_date, item_id)
    )''')
    db.commit()
    return db

def _has_portal_session():
    """True when the request carries a normal portal login session."""
    return bool(
        session.get('authenticated')
        or session.get('landing_authenticated')
        or session.get('entra_user')
        or _is_token_valid(request)
    )


def _has_readonly_api_token():
    """True when the request presents the read-only Muse API token."""
    presented = extract_api_token(
        request.headers.get('Authorization', ''),
        request.headers.get('X-API-Token', ''),
    )
    return is_valid_api_token(presented, MUSE_READONLY_API_TOKEN)


def _checklist_read_allowed():
    return _has_portal_session() or _has_readonly_api_token()


def _checklist_write_allowed():
    # The read-only token must never be able to change ticks.
    return _has_portal_session()


@app.route('/api/checklist/<week_date>', methods=['GET'])
def checklist_get(week_date):
    """Return all saved item states for a given week (YYYY-MM-DD)."""
    if not _checklist_read_allowed():
        return jsonify({'error': 'unauthorized'}), 401
    try:
        db = _get_checklist_db()
        rows = db.execute('SELECT item_id, checked FROM checklist_state WHERE week_date = ?', (week_date,)).fetchall()
        db.close()
        return jsonify({row[0]: bool(row[1]) for row in rows})
    except Exception as e:
        return jsonify({'error': str(e)}), 500

@app.route('/api/checklist/<week_date>', methods=['POST'])
def checklist_save(week_date):
    """Save item states for a given week. Body: { item_id: bool, ... }"""
    if not _checklist_write_allowed():
        return jsonify({'error': 'unauthorized'}), 401
    try:
        data = request.get_json(force=True)
        if not isinstance(data, dict):
            return jsonify({'error': 'Invalid payload'}), 400
        db = _get_checklist_db()
        for item_id, checked in data.items():
            db.execute(
                'INSERT OR REPLACE INTO checklist_state (week_date, item_id, checked) VALUES (?, ?, ?)',
                (week_date, item_id, 1 if checked else 0)
            )
        db.commit()
        db.close()
        return jsonify({'ok': True})
    except Exception as e:
        return jsonify({'error': str(e)}), 500

@app.route('/api/checklist', methods=['GET'])
def checklist_get_all():
    """Return all saved checklist states grouped by week_date."""
    if not _checklist_read_allowed():
        return jsonify({'error': 'unauthorized'}), 401
    try:
        db = _get_checklist_db()
        rows = db.execute('SELECT week_date, item_id, checked FROM checklist_state ORDER BY week_date').fetchall()
        db.close()
        result = {}
        for week_date, item_id, checked in rows:
            if week_date not in result:
                result[week_date] = {}
            result[week_date][item_id] = bool(checked)
        return jsonify(result)
    except Exception as e:
        return jsonify({'error': str(e)}), 500


@app.route('/api/readonly/service/<service_date>', methods=['GET'])
def readonly_service(service_date):
    """Read-only view for Muse reminders.

    Returns the checklist ticks and the mededelingen editor rows for one
    service date (YYYY-MM-DD), so reminders can skip anything Vega has
    already ticked or inserted. Requires the MUSE_READONLY_API_TOKEN
    bearer token (or a normal portal session). Never writes anything.
    """
    if not MUSE_READONLY_API_TOKEN and not _has_portal_session():
        return jsonify({'error': 'readonly API disabled'}), 503
    if not _checklist_read_allowed():
        return jsonify({'error': 'unauthorized'}), 401
    try:
        service_day = datetime.strptime(service_date, '%Y-%m-%d').date()
    except ValueError:
        return jsonify({'error': 'service_date must be YYYY-MM-DD'}), 400

    checklist = {}
    try:
        db = _get_checklist_db()
        rows = db.execute(
            'SELECT item_id, checked FROM checklist_state WHERE week_date = ?',
            (service_date,),
        ).fetchall()
        db.close()
        checklist = {row[0]: bool(row[1]) for row in rows}
    except Exception as e:
        return jsonify({'error': f'checklist unavailable: {e}'}), 500

    mededelingen = []
    mededelingen_error = None
    try:
        reader = DropboxExcelReader()
        editor_rows = reader.get_mededelingen_rows(
            service_day.year,
            reference=datetime(service_day.year, service_day.month, service_day.day),
        )
        mededelingen = [sanitize_row(row, service_day) for row in editor_rows]
    except Exception as e:
        mededelingen_error = str(e)

    return jsonify({
        'service_date': service_date,
        'checklist': checklist,
        'mededelingen': mededelingen,
        'mededelingen_applicable_count': sum(
            1 for row in mededelingen if row['applies_to_service']
        ),
        'mededelingen_error': mededelingen_error,
    })


def _is_token_valid(request):
    """Check if the iframe token is valid in the URL."""
    token = request.args.get('token', '')
    return token and token == IFRAME_TOKEN

_msal_app = None

def _microsoft_client():
    """Lazily create the MSAL confidential client for Entra SSO."""
    global _msal_app
    if _msal_app is None:
        import msal
        _msal_app = msal.ConfidentialClientApplication(
            MICROSOFT_CLIENT_ID,
            authority=f'https://login.microsoftonline.com/{MICROSOFT_TENANT_ID}',
            client_credential=MICROSOFT_CLIENT_SECRET)
    return _msal_app

_entra_jwks_client = None

def _validate_entra_id_token(id_token):
    """Verify Entra ID token signature, audience and issuer; return claims or None."""
    global _entra_jwks_client
    import jwt as pyjwt
    if _entra_jwks_client is None:
        _entra_jwks_client = pyjwt.PyJWKClient(
            f'https://login.microsoftonline.com/{MICROSOFT_TENANT_ID}/discovery/v2.0/keys')
    try:
        signing_key = _entra_jwks_client.get_signing_key_from_jwt(id_token)
        return pyjwt.decode(
            id_token,
            signing_key.key,
            algorithms=['RS256'],
            audience=MICROSOFT_CLIENT_ID,
            issuer=f'https://login.microsoftonline.com/{MICROSOFT_TENANT_ID}/v2.0')
    except Exception as e:
        print(f'[SSO] id_token validation failed: {e}')
        return None

def _user_in_group(group_id):
    """True if the current SSO user belongs to the given Entra group."""
    return bool(group_id) and group_id in set(session.get('entra_user', {}).get('groups') or [])

def _requires_kerkenraad(path):
    """True if this path is restricted to the Kerkenraad group."""
    if not ENTRA_KERKENRAAD_GROUP_ID:
        return False
    # Iframe routes are gated by their own token instead
    if path.endswith('-iframe') or '-iframe/' in path:
        return False
    return any(path == p or path.startswith(p + '/') or path.startswith(p + '-')
               for p in KERKENRAAD_PATH_PREFIXES)

def _password_required(f):
    from functools import wraps
    @wraps(f)
    def decorated(*args, **kwargs):
        # Check iframe token first
        if _is_token_valid(request):
            session['authenticated'] = True
            return f(*args, **kwargs)
        # Then check SSO session
        if session.get('entra_user'):
            if _requires_kerkenraad(request.path) and not _user_in_group(ENTRA_KERKENRAAD_GROUP_ID):
                return render_template('forbidden.html'), 403
            return f(*args, **kwargs)
        # Then check password / SSO
        if SITE_PASSWORD and not session.get('authenticated'):
            return redirect(url_for('login_page', next=request.path))
        return f(*args, **kwargs)
    return decorated

def _landing_password_required(f):
    from functools import wraps
    @wraps(f)
    def decorated(*args, **kwargs):
        # Check iframe token first
        if _is_token_valid(request):
            session['landing_authenticated'] = True
            return f(*args, **kwargs)
        # Then check SSO session
        if session.get('entra_user'):
            return f(*args, **kwargs)
        # Then check password / SSO
        if LANDING_PASSWORD and not session.get('landing_authenticated'):
            return redirect(url_for('login_page', next=request.path))
        return f(*args, **kwargs)
    return decorated

@app.route('/login', methods=['GET', 'POST'])
def login_page():
    error = None
    # Check if iframe token is valid - if so, redirect to next page
    if _is_token_valid(request):
        next_url = request.args.get('next') or '/'
        session['authenticated'] = True
        session['landing_authenticated'] = True
        return redirect(next_url)
    
    if request.method == 'POST':
        password = request.form.get('password')
        # Check both passwords - landing password first, then site password
        if password == LANDING_PASSWORD:
            session['landing_authenticated'] = True
            next_url = request.args.get('next') or '/'
            return redirect(next_url)
        elif password == SITE_PASSWORD:
            session['authenticated'] = True
            next_url = request.args.get('next') or '/'
            return redirect(next_url)
        error = 'Onjuist wachtwoord. Probeer opnieuw.'
    show_password_form = (not MICROSOFT_SSO_ENABLED
                          or request.args.get('fallback') == '1'
                          or request.method == 'POST')
    return render_template('login.html', error=error,
                           next=request.args.get('next', '/'),
                           sso_enabled=MICROSOFT_SSO_ENABLED,
                           show_password_form=show_password_form)

@app.route('/login/microsoft')
def login_microsoft():
    """Start Microsoft Entra ID sign-in (OIDC auth code flow)."""
    if not MICROSOFT_SSO_ENABLED:
        return redirect(url_for('login_page'))
    next_url = request.args.get('next') or '/'
    if not next_url.startswith('/'):
        next_url = '/'
    try:
        flow = _microsoft_client().initiate_auth_code_flow(
            scopes=[],  # openid/profile/offline_access are added automatically
            redirect_uri=url_for('microsoft_callback', _external=True))
    except Exception as e:
        print(f'[SSO] failed to start sign-in: {e}')
        return render_template('login.html',
                               error='Microsoft sign-in is temporarily unavailable. Use the password.',
                               next='/', sso_enabled=MICROSOFT_SSO_ENABLED)
    session['entra_auth_flow'] = flow
    session['entra_next'] = next_url
    return redirect(flow['auth_uri'])

@app.route('/auth/microsoft/callback')
def microsoft_callback():
    """Complete Entra ID sign-in and establish the app session."""
    if not MICROSOFT_SSO_ENABLED:
        return redirect(url_for('login_page'))
    flow = session.pop('entra_auth_flow', None)
    next_url = session.pop('entra_next', '/')
    error_msg = 'Microsoft sign-in was cancelled or failed. Try again or use the password.'
    if not flow:
        return render_template('login.html', error=error_msg, next='/',
                               sso_enabled=MICROSOFT_SSO_ENABLED)
    try:
        result = _microsoft_client().acquire_token_by_auth_code_flow(flow, request.args)
    except Exception as e:
        print(f'[SSO] token exchange failed: {e}')
        return render_template('login.html', error=error_msg, next='/',
                               sso_enabled=MICROSOFT_SSO_ENABLED)
    claims = _validate_entra_id_token(result.get('id_token', ''))
    if not claims or claims.get('tid') != MICROSOFT_TENANT_ID:
        return render_template('login.html', error=error_msg, next='/',
                               sso_enabled=MICROSOFT_SSO_ENABLED)
    session['authenticated'] = True
    session['landing_authenticated'] = True
    user_groups = set(claims.get('groups') or [])
    if ENTRA_SITE_GROUP_ID and ENTRA_SITE_GROUP_ID not in user_groups:
        return render_template('login.html',
                               error='Your account is not allowed to access this application.',
                               next='/', sso_enabled=MICROSOFT_SSO_ENABLED,
                               show_password_form=False)
    session['entra_user'] = {
        'name':   claims.get('name', ''),
        'email':  claims.get('preferred_username') or claims.get('email', ''),
        'oid':    claims.get('oid', ''),
        'groups': list(user_groups),
    }
    return redirect(next_url)

@app.route('/logout')
def logout():
    """Clear app session; if signed in via Microsoft, also end the Entra session."""
    from urllib.parse import quote
    was_sso = bool(session.get('entra_user'))
    session.clear()
    if MICROSOFT_SSO_ENABLED and was_sso:
        post_logout = quote(url_for('signed_out', _external=True), safe='')
        return redirect(
            f'https://login.microsoftonline.com/{MICROSOFT_TENANT_ID}/oauth2/v2.0/logout'
            f'?post_logout_redirect_uri={post_logout}')
    return redirect('/')

@app.route('/signed-out')
def signed_out():
    """Landing page after Microsoft sign-out."""
    return render_template('signed_out.html')

@app.route('/verify-password', methods=['POST'])
def verify_password():
    from flask import jsonify
    pw = request.get_json(silent=True) or {}
    password = pw.get('password')
    # Check both passwords
    if password == LANDING_PASSWORD:
        session['landing_authenticated'] = True
        return jsonify({'ok': True})
    elif password == SITE_PASSWORD:
        session['authenticated'] = True
        return jsonify({'ok': True})
    return jsonify({'ok': False}), 401

UPLOAD_DIR = os.path.join(os.path.dirname(__file__), 'output', '_uploads')
os.makedirs(UPLOAD_DIR, exist_ok=True)

# Cache takenrooster on startup (auto-expires so manual Excel edits show up)
_takenrooster_cache = None
_takenrooster_cache_year = None
_takenrooster_cache_ts = 0
_TAKENROOSTER_CACHE_TTL = int(os.environ.get('TAKENROOSTER_CACHE_TTL', 600))

# Cache bijbelbasics KND data (slug -> {title, verse, date_day, date_month})
_knd_cache = None
_KND_DUTCH_MONTHS = {
    'januari':1,'februari':2,'maart':3,'april':4,'mei':5,'juni':6,
    'juli':7,'augustus':8,'september':9,'oktober':10,'november':11,'december':12
}


def _load_knd_cache():
    global _knd_cache
    if _knd_cache is not None:
        return _knd_cache
    try:
        r = _requests.get('https://www.bijbelbasics.nl/programma/', timeout=10)
        soup = _BS(r.text, 'html.parser')
        lines = [l.strip() for l in soup.get_text(separator='\n').split('\n') if l.strip()]
        date_pat = re.compile(
            r'^(?:zondag|zaterdag|vrijdag)\s+(\d+)\s+(\w+)\s+(\d{4})$', re.I)
        verse_start = re.compile(r'^([A-Z][a-zA-Zë]+)\s+(\d+:\d+)$')
        verse_end   = re.compile(r'^-\s*(\d+:\d+)$')
        entries = []
        for i, line in enumerate(lines):
            m = date_pat.match(line)
            if not m:
                continue
            day       = int(m.group(1))
            month_num = _KND_DUTCH_MONTHS.get(m.group(2).lower(), 0)
            year      = int(m.group(3))
            if not month_num:
                continue
            # title is the line before the date
            title = lines[i - 1] if i > 0 else ''
            # verse: next two lines are "Book X:Y" and "- X:Z"
            verse = ''
            if i + 2 < len(lines):
                ms = verse_start.match(lines[i + 1])
                me = verse_end.match(lines[i + 2])
                if ms and me:
                    verse = f"{ms.group(1)} {ms.group(2)} - {me.group(1)}"
                elif ms:
                    verse = f"{ms.group(1)} {ms.group(2)}"
            entries.append({'title': title, 'verse': verse,
                            'day': day, 'month': month_num, 'year': year})
        _knd_cache = entries
    except Exception as e:
        # Don't cache on error - allow retry on next request
        print(f'[KND] Error loading from bijbelbasics.nl: {e}')
        return []
    return _knd_cache


def _get_takenrooster():
    global _takenrooster_cache, _takenrooster_cache_year, _takenrooster_cache_ts
    stale = (time.time() - _takenrooster_cache_ts) > _TAKENROOSTER_CACHE_TTL
    if _takenrooster_cache is None or _takenrooster_cache_year != datetime.now().year or stale:
        reader = DropboxExcelReader()
        _takenrooster_cache = reader.get_takenrooster()
        _takenrooster_cache_year = datetime.now().year
        _takenrooster_cache_ts = time.time()
    return _takenrooster_cache


def _get_mededelingen_dates():
    taken = _get_takenrooster()
    dutch_months = [
        'januari', 'februari', 'maart', 'april', 'mei', 'juni',
        'juli', 'augustus', 'september', 'oktober', 'november', 'december'
    ]
    dutch_days = ['maandag', 'dinsdag', 'woensdag', 'donderdag',
                  'vrijdag', 'zaterdag', 'zondag']

    today = datetime.now().date()
    dates = []
    for entry in taken['entries']:
        d = entry['date']
        if hasattr(d, 'date'):
            d_date = d.date()
        else:
            d_date = d
        if d_date < today:
            continue
        opm_med = entry.get('opmerking', '')
        opm_clean_med = ''
        if opm_med:
            opm_clean_med = opm_med.split('OLE')[0].strip().rstrip(',').strip()
            if not opm_clean_med and 'OLE' in opm_med:
                opm_clean_med = 'OLE'
        suffix = f"  —  {entry['predikant']}"
        if opm_clean_med:
            suffix += f" ({opm_clean_med})"
        label = f"{dutch_days[d.weekday()]} {d.day} {dutch_months[d.month - 1]} {d.year}{suffix}"
        dates.append({
            'value': d.strftime('%Y-%m-%d'),
            'label': label,
            'day_idx':   d.weekday(),
            'month_idx': d.month - 1,
            'day_num':   d.day,
            'year':      d.year,
            'suffix':    suffix,
            'predikant': entry['predikant'],
            'ovd': entry.get('ovd', ''),
            'predikant_email': entry.get('predikant_email', ''),
            'beamer_email':    entry.get('beamer_email', ''),
            'beamer':          entry.get('beamer', ''),
            '1eo':             entry.get('1eo', ''),
            '1eo_email':       entry.get('1eo_email', ''),
            'opmerking':       entry.get('opmerking', ''),
            'tijd':            entry.get('tijd', '10:30') or '10:30',
            'youtube_link':    entry.get('youtube_link', ''),
        })

    return dates


def _get_takenrooster_and_render_page():
    template = 'mededelingen-iframe.html' if request.path == '/mededelingen-iframe' else 'mededelingen.html'
    return render_template(template, dates=_get_mededelingen_dates())


@app.route('/mededelingen-editor')
@_password_required
def mededelingen_editor():
    """Per-section mededelingen editor with metadata."""
    from data_sources.dropbox_reader import DropboxExcelReader
    explicit_year = request.args.get('year', type=int)
    year = explicit_year or datetime.now().year
    rows = []
    takenrooster_dates = []
    try:
        reader = DropboxExcelReader()
        # Auto-creates the new year workbook (carry-over rows) when it
        # is missing/blank; falls back to the previous year if that fails.
        rows = reader.get_mededelingen_rows(year)
        if rows and not explicit_year and not reader._load_mededelingen_rows(year):
            # Rollover could not create the new file: edit the previous
            # year's workbook so saves land in a file that exists.
            year -= 1
        reader.cleanup_mededelingen_images(year)
        taken = _get_takenrooster()
        for entry in (taken.get('all_entries') or taken.get('entries', [])):
            d = entry['date']
            if hasattr(d, 'date'):
                d = d.date()
            if year <= d.year <= year + 1:
                takenrooster_dates.append(d.strftime('%Y-%m-%d'))
        takenrooster_dates = sorted(set(takenrooster_dates))
    except Exception as e:
        print(f'[MededelingenEditor] Could not load rows: {e}')

    def _short(d):
        return f"{d[8:10]}-{d[5:7]}-{d[2:4]}" if d and len(d) >= 10 else (d or '')
    for r in rows:
        r['first_short'] = _short(r.get('first_date', ''))
        r['last_short'] = _short(r.get('last_date', ''))

    try:
        from bulletin_settings import load_settings
        bulletin_settings, _settings_saved = load_settings()
    except Exception as e:
        print(f'[MededelingenEditor] Could not load bulletin settings: {e}')
        bulletin_settings = {'jaarthema': {'year': '', 'nl': '', 'id': ''},
                             'vakantieplanning': {'year': '', 'predikanten': []}}

    return render_template('mededelingen_editor.html',
                           year=year,
                           today=datetime.now().strftime('%Y-%m-%d'),
                           takenrooster_dates=takenrooster_dates,
                           bulletin_settings=bulletin_settings,
                           rows=rows)


@app.route('/mededelingen-editor-settings', methods=['POST'])
@_password_required
def mededelingen_editor_settings():
    """Save Jaarthema + Vakantieplanning predikanten settings."""
    from bulletin_settings import save_settings
    data = request.get_json() or {}
    try:
        cleaned = save_settings(data)
    except ValueError as e:
        return jsonify({'error': str(e)}), 400
    except Exception as e:
        return jsonify({'error': f'Opslaan mislukt: {e}'}), 500
    return jsonify({'success': True, 'settings': cleaned})


@app.route('/mededelingen-editor-data')
@_password_required
def mededelingen_editor_data():
    """Return all year sheet rows for the selected year."""
    from data_sources.dropbox_reader import DropboxExcelReader
    year = request.args.get('year', type=int)
    if not year:
        date_str = request.args.get('date', '')
        if not date_str:
            return jsonify({'error': 'No year or date'}), 400
        try:
            year = datetime.strptime(date_str, '%Y-%m-%d').year
        except ValueError:
            return jsonify({'error': 'Invalid date'}), 400

    reader = DropboxExcelReader()
    rows = reader.get_mededelingen_rows(year, allow_fallback=False)
    if not rows:
        year -= 1
        rows = reader.get_mededelingen_rows(year, allow_fallback=False)
    return jsonify({'year': year, 'rows': rows})


@app.route('/mededelingen-editor-save', methods=['POST'])
@_password_required
def mededelingen_editor_save():
    """Save one year sheet row and recompute Output."""
    from data_sources.dropbox_reader import DropboxExcelReader
    data = request.get_json() or {}
    print(f"[save request] data={data!r}")
    year = data.get('year')
    row_index = data.get('row_index')
    if not year or row_index is None:
        print(f"[save request] bad request year={year!r} row_index={row_index!r}")
        return jsonify({'error': 'Missing year or row_index'}), 400

    reader = DropboxExcelReader()
    result = reader.save_mededelingen_row(year, row_index, {
        'category': data.get('category', ''),
        'type': data.get('type', ''),
        'nl': data.get('nl', ''),
        'id': data.get('id', ''),
        'first_date': data.get('first_date', ''),
        'last_date': data.get('last_date', ''),
        'event_date': data.get('event_date', ''),
        'source': data.get('source', ''),
        'status': data.get('status', ''),
    })
    if result.get('success'):
        # Store voorlezen override only when the checkbox is on; cleared otherwise
        if data.get('voorlezen_different'):
            reader.save_voorlezen_override(year, row_index,
                                           data.get('voorlezen_nl', ''),
                                           data.get('voorlezen_id', ''))
        else:
            reader.save_voorlezen_override(year, row_index)
        return jsonify({'success': True})
    return jsonify({'error': result.get('error', 'Unknown error')}), 500


@app.route('/mededelingen-editor-add', methods=['POST'])
@_password_required
def mededelingen_editor_add():
    """Append a new year sheet row and recompute Output."""
    from data_sources.dropbox_reader import DropboxExcelReader
    data = request.get_json() or {}
    year = data.get('year')
    if not year:
        return jsonify({'error': 'Missing year'}), 400

    reader = DropboxExcelReader()
    result = reader.add_mededelingen_row(year, {
        'category': data.get('category', 'Regionale'),
        'type': data.get('type', 'Others'),
        'nl': data.get('nl', ''),
        'id': data.get('id', ''),
        'first_date': data.get('first_date', ''),
        'last_date': data.get('last_date', ''),
        'event_date': data.get('event_date', ''),
        'source': data.get('source', 'web'),
        'status': data.get('status', 'Active'),
    })
    if result.get('success'):
        if data.get('voorlezen_different'):
            reader.save_voorlezen_override(year, result.get('row_index'),
                                           data.get('voorlezen_nl', ''),
                                           data.get('voorlezen_id', ''))
        return jsonify({'success': True, 'row_index': result.get('row_index')})
    return jsonify({'error': result.get('error', 'Unknown error')}), 500


@app.route('/mededelingen-upload-image', methods=['POST'])
@_password_required
def mededelingen_upload_image():
    """Store one or more images per mededelingen row on /data and keep a JSON sidecar."""
    import uuid
    from werkzeug.utils import secure_filename
    from data_sources.dropbox_reader import (
        MEDEDELINGEN_IMG_DIR, _mededelingen_image_meta, _save_mededelingen_image_meta
    )

    year = request.form.get('year', type=int)
    row_index = request.form.get('row_index', type=int)
    files = request.files.getlist('image')
    if not files or year is None or row_index is None:
        return jsonify({'error': 'Missing year, row_index or file'}), 400

    out_dir = os.path.join(MEDEDELINGEN_IMG_DIR, str(year), str(row_index))
    os.makedirs(out_dir, exist_ok=True)

    saved = []
    for file in files:
        if not file.filename:
            continue
        ext = secure_filename(file.filename).rsplit('.', 1)[-1].lower()
        if ext not in {'png', 'jpg', 'jpeg', 'gif', 'webp', 'bmp'}:
            continue
        filename = f"{uuid.uuid4().hex}.{ext}"
        out_path = os.path.join(out_dir, filename)
        file.save(out_path)
        saved.append({
            'filename': filename,
            'original_name': secure_filename(file.filename),
            'url': f"/mededelingen-image/{year}/{row_index}/{filename}",
        })

    if not saved:
        return jsonify({'error': 'No valid images uploaded'}), 400

    meta = _mededelingen_image_meta()
    key = f"{year}-{row_index}"
    existing = meta.get(key)
    if isinstance(existing, dict):
        existing = [existing]
    elif not isinstance(existing, list):
        existing = []
    existing.extend(saved)
    meta[key] = existing
    _save_mededelingen_image_meta(meta)

    return jsonify({'success': True, 'images': saved})


@app.route('/mededelingen-delete-image', methods=['POST'])
@_password_required
def mededelingen_delete_image():
    import os
    from data_sources.dropbox_reader import (
        MEDEDELINGEN_IMG_DIR, _mededelingen_image_meta, _save_mededelingen_image_meta
    )
    data = request.get_json() or {}
    year = data.get('year')
    row_index = data.get('row_index')
    filename = data.get('filename')
    if year is None or row_index is None:
        return jsonify({'error': 'Missing year or row_index'}), 400

    meta = _mededelingen_image_meta()
    key = f"{year}-{row_index}"
    recs = meta.get(key)
    if recs:
        if isinstance(recs, dict):
            recs = [recs]
        elif not isinstance(recs, list):
            recs = []
        target = next((r for r in recs if r.get('filename') == filename), None)
        if target:
            path = os.path.join(MEDEDELINGEN_IMG_DIR, str(year), str(row_index), target['filename'])
            try:
                if os.path.exists(path):
                    os.remove(path)
            except Exception as e:
                print(f'[Mededelingen] Could not delete image: {e}')
        recs = [r for r in recs if r.get('filename') != filename]
        if recs:
            meta[key] = recs
        else:
            del meta[key]
        _save_mededelingen_image_meta(meta)

    return jsonify({'success': True})


@app.route('/mededelingen-image/<int:year>/<int:row_index>/<filename>')
def mededelingen_image(year, row_index, filename):
    from data_sources.dropbox_reader import MEDEDELINGEN_IMG_DIR
    directory = os.path.join(MEDEDELINGEN_IMG_DIR, str(year), str(row_index))
    return send_from_directory(directory, filename)


@app.route('/')
@_landing_password_required
def home():
    # Build schedule data for the date picker on the landing page
    schedule_dates = []
    try:
        taken = _get_takenrooster()
        dutch_months = ['januari','februari','maart','april','mei','juni',
                        'juli','augustus','september','oktober','november','december']
        dutch_days = ['maandag','dinsdag','woensdag','donderdag','vrijdag','zaterdag','zondag']
        today = datetime.now().date()
        for entry in taken.get('entries', []):
            d = entry['date']
            d_date = d.date() if hasattr(d, 'date') else d
            if d_date < today:
                continue
            label = f"{dutch_days[d.weekday()]} {d.day} {dutch_months[d.month - 1]} {d.year}"
            schedule_dates.append({
                'value': d.strftime('%Y-%m-%d'),
                'label': label,
                'day_idx': d.weekday(),
                'month_idx': d.month - 1,
                'day_num': d.day,
                'year': d.year,
                'predikant': entry.get('predikant', ''),
                'ovd': entry.get('ovd', ''),
                '1eo': entry.get('1eo', ''),
                'beamer': entry.get('beamer', ''),
                'muziek': entry.get('muziek', ''),
                'voorzangers': entry.get('voorzangers', ''),
                'multimedia': entry.get('multimedia', ''),
                'knd': entry.get('knd', ''),
                'tieners': entry.get('tieners', ''),
                'bijbellezers': entry.get('bijbellezers', ''),
                'opmerking': entry.get('opmerking', ''),
                'tijd': entry.get('tijd', '10:30') or '10:30',
            })
    except Exception as e:
        print(f"[Home] takenrooster load error: {e}")
    return render_template('home.html', schedule_dates=schedule_dates)

ROOSTER_EDIT_CODE = os.environ.get('ROOSTER_EDIT_CODE', '')


def _rooster_services(horizon_days=90, include_recent_past=True):
    """Upcoming service entries for the public roster pages.

    horizon_days: window into the future (None = every entry in the workbook).
    include_recent_past: include the last 4 weeks (for duty context/history).
    """
    services = []
    try:
        taken = _get_takenrooster()
        today = datetime.now().date()
        if horizon_days:
            # End of next quarter: e.g. in Nov (Q4) the window runs to 31 Mar (end of Q1)
            next_q_first_month = ((today.month - 1) // 3 * 3 + 3) % 12 + 1
            next_q_year = today.year + (1 if today.month >= 10 else 0)
            end_month = next_q_first_month + 2
            end_year = next_q_year + (1 if end_month > 12 else 0)
            end_month = (end_month - 1) % 12 + 1
            horizon = datetime(end_year, end_month, 1).date() + timedelta(days=31)
            horizon = horizon.replace(day=1) - timedelta(days=1)
        else:
            horizon = None
        # Bijbellezers history: last 4 weeks, but not before the column existed
        start = max(today - timedelta(days=28), datetime(2026, 11, 15).date()) if include_recent_past else today
        for e in (taken.get('all_entries') or taken.get('entries', [])):
            d = e.get('date')
            if not d or d.date() < start or (horizon and d.date() > horizon):
                continue
            services.append({
                'value': d.strftime('%Y-%m-%d'),
                'day_idx': d.weekday(),
                'month_idx': d.month - 1,
                'day_num': d.day,
                'year': d.year,
                'tijd': e.get('tijd', ''),
                'dienst': (e.get('opmerking', '').split(':')[0] or '').strip(),
                'predikant': e.get('predikant', ''),
                'ovd': e.get('ovd', ''),
                '1eo': e.get('1eo', ''),
                'beamer': e.get('beamer', ''),
                'muziek': e.get('muziek', ''),
                'voorzangers': e.get('voorzangers', ''),
                'multimedia': e.get('multimedia', ''),
                'knd': e.get('knd', ''),
                'tieners': e.get('tieners', ''),
                'bijbellezers': e.get('bijbellezers', ''),
                'past': d.date() < today,
            })
    except Exception as ex:
        print(f"[Rooster] load error: {ex}")
    return services


@app.route('/rooster')
def rooster_page():
    """Public mobile-friendly duty roster. Unauthenticated but unindexed
    (robots.txt already disallows the site; page also carries noindex)."""
    return render_template('rooster.html', services=_rooster_services(),
                           edit_code_required=bool(ROOSTER_EDIT_CODE),
                           embed=request.args.get('embed') == '1')


@app.route('/rooster/persoon')
def rooster_persoon_page():
    """Public 'my duties' lookup: pick a name, see upcoming duty dates/roles.
    Covers every service from today through the end of the workbook."""
    return render_template('rooster_persoon.html', services=_rooster_services(horizon_days=None, include_recent_past=False),
                           embed=request.args.get('embed') == '1')


@app.route('/rooster/bijbellezers', methods=['POST'])
@app.route('/rooster/duty', methods=['POST'])
def rooster_bijbellezers_save():
    """Public endpoint to update an editable duty field for a service date.
    Writable fields: bijbellezers, beamer, muziek, voorzangers, multimedia,
    knd, tieners. Only for today/future dates; an optional shared edit code
    (ROOSTER_EDIT_CODE) can be enforced via env."""
    data = request.get_json(silent=True) or {}
    if ROOSTER_EDIT_CODE and data.get('code') != ROOSTER_EDIT_CODE:
        return jsonify({'ok': False, 'error': 'Ongeldige bewerkcode'}), 403
    field = (data.get('field') or 'bijbellezers').strip().lower()
    if field not in DropboxExcelReader.DUTY_COLUMNS:
        return jsonify({'ok': False, 'error': 'Dit veld kan niet bewerkt worden'}), 400
    date_str = (data.get('date') or '').strip()
    value = (data.get('value') or '').strip()[:400]
    try:
        service_date = datetime.strptime(date_str, '%Y-%m-%d')
    except Exception:
        return jsonify({'ok': False, 'error': 'Ongeldige datum'}), 400
    if service_date.date() < datetime.now().date():
        return jsonify({'ok': False, 'error': 'Alleen toekomstige diensten zijn aanpasbaar'}), 400
    result = DropboxExcelReader().save_takenrooster_duty(service_date, field, value)
    if result.get('ok'):
        global _takenrooster_cache
        _takenrooster_cache = None
    return jsonify(result)


@app.route('/rooster/gebedspunten', methods=['GET'])
def rooster_gebedspunten_page():
    """Public gebedspunten (prayer points) page: view/print the SharePoint
    Gebedspunten.txt in the browser and edit it in place (same optional
    ROOSTER_EDIT_CODE gate as the bijbellezers editor)."""
    result = DropboxExcelReader().get_gebedspunten()
    return render_template('gebedspunten.html',
                           text=result.get('text', ''),
                           source_name=result.get('name', ''),
                           modified=result.get('modified', ''),
                           load_error=None if result.get('ok') else result.get('error'),
                           edit_code_required=bool(ROOSTER_EDIT_CODE))


@app.route('/rooster/gebedspunten', methods=['POST'])
def rooster_gebedspunten_save():
    """Save edited gebedspunten text back to the SharePoint source file."""
    data = request.get_json(silent=True) or {}
    if ROOSTER_EDIT_CODE and data.get('code') != ROOSTER_EDIT_CODE:
        return jsonify({'ok': False, 'error': 'Ongeldige bewerkcode'}), 403
    text = (data.get('text') or '')[:20000]
    name = (data.get('name') or '').strip()
    return jsonify(DropboxExcelReader().save_gebedspunten(text, name))


@app.route('/takenrooster-iframe')
@_landing_password_required
def takenrooster_iframe():
    # Compact takenrooster for iframe embedding
    schedule_dates = []
    try:
        taken = _get_takenrooster()
        dutch_months = ['januari','februari','maart','april','mei','juni',
                        'juli','augustus','september','oktober','november','december']
        dutch_days = ['maandag','dinsdag','woensdag','donderdag','vrijdag','zaterdag','zondag']
        today = datetime.now().date()
        for entry in taken.get('entries', []):
            d = entry['date']
            d_date = d.date() if hasattr(d, 'date') else d
            if d_date < today:
                continue
            label = f"{dutch_days[d.weekday()]} {d.day} {dutch_months[d.month - 1]} {d.year}"
            schedule_dates.append({
                'value': d.strftime('%Y-%m-%d'),
                'label': label,
                'day_idx': d.weekday(),
                'month_idx': d.month - 1,
                'day_num': d.day,
                'year': d.year,
                'predikant': entry.get('predikant', ''),
                'ovd': entry.get('ovd', ''),
                '1eo': entry.get('1eo', ''),
                'beamer': entry.get('beamer', ''),
                'muziek': entry.get('muziek', ''),
                'voorzangers': entry.get('voorzangers', ''),
                'multimedia': entry.get('multimedia', ''),
                'knd': entry.get('knd', ''),
                'tieners': entry.get('tieners', ''),
                'bijbellezers': entry.get('bijbellezers', ''),
                'opmerking': entry.get('opmerking', ''),
            })
    except Exception as e:
        print(f"[Iframe] takenrooster load error: {e}")
    return render_template('takenrooster-iframe.html', dates=schedule_dates)



@app.route('/proxy-download')
@_password_required
def proxy_download():
    """Fetch a remote file and serve it as an attachment so the browser downloads it instead of opening it."""
    import requests as _req
    from flask import Response as _Resp
    url = request.args.get('url', '')
    filename = request.args.get('filename', 'download.pdf')
    if not url:
        return 'No URL provided', 400
    try:
        r = _req.get(url, timeout=20, stream=True)
        r.raise_for_status()
        content_type = r.headers.get('Content-Type', 'application/octet-stream')
        def generate():
            for chunk in r.iter_content(chunk_size=8192):
                yield chunk
        headers = {
            'Content-Disposition': f'attachment; filename="{filename}"',
            'Content-Type': content_type,
        }
        return _Resp(generate(), headers=headers)
    except Exception as e:
        return f'Download failed: {e}', 500


@app.route('/mededelingen')
@_password_required
def mededelingen_index():
    return _get_takenrooster_and_render_page()


@app.route('/mededelingen-iframe')
@_password_required
def mededelingen_iframe():
    # Compact mededelingen generator for iframe embedding
    return _get_takenrooster_and_render_page()


@app.route('/preekbevestiging')
@_password_required
def preekbevestiging_index():
    taken = _get_takenrooster()
    dutch_months = [
        'januari', 'februari', 'maart', 'april', 'mei', 'juni',
        'juli', 'augustus', 'september', 'oktober', 'november', 'december'
    ]
    dutch_days = ['maandag', 'dinsdag', 'woensdag', 'donderdag',
                  'vrijdag', 'zaterdag', 'zondag']
    today = datetime.now().date()
    dates = []
    for entry in taken['entries']:
        d = entry['date']
        d_date = d.date() if hasattr(d, 'date') else d
        if d_date < today:
            continue
        opm = entry.get('opmerking', '')
        opm_clean = ''
        if opm:
            opm_clean = opm.split('OLE')[0].strip().rstrip(',').strip()
            if not opm_clean and 'OLE' in opm:
                opm_clean = 'OLE'
        pb_suffix = f"  —  {entry['predikant']}"
        if opm_clean:
            pb_suffix += f" ({opm_clean})"
        label = f"{dutch_days[d.weekday()]} {d.day} {dutch_months[d.month - 1]} {d.year}{pb_suffix}"
        dates.append({
            'value':        d.strftime('%Y-%m-%d'),
            'label':        label,
            'day_idx':      d.weekday(),
            'month_idx':    d.month - 1,
            'day_num':      d.day,
            'year':         d.year,
            'suffix':       pb_suffix,
            'predikant':    entry['predikant'],
            'ovd':          entry.get('ovd', ''),
            'ovd_email':    entry.get('ovd_email', ''),
            '1eo':          entry.get('1eo', ''),
            '1eo_email':    entry.get('1eo_email', ''),
            'beamer':       entry.get('beamer', ''),
            'beamer_email': entry.get('beamer_email', ''),
            'dag':          entry.get('dag', ''),
            'tijd':            entry.get('tijd', '10:30') or '10:30',
            'opmerking':       opm,
            'predikant_email': entry.get('predikant_email', ''),
            'muziek':          entry.get('muziek', ''),
            'voorzangers':  entry.get('voorzangers', ''),
            'multimedia':   entry.get('multimedia', ''),
            'knd':          entry.get('knd', ''),
            'tieners':      entry.get('tieners', ''),
            'unresolved_names': entry.get('unresolved_names', []),
        })
    template = 'preekbevestiging-iframe.html' if request.path == '/preekbevestiging-iframe' else 'preekbevestiging.html'
    return render_template(template, dates=dates)


@app.route('/preekbevestiging-iframe')
@_password_required
def preekbevestiging_iframe():
    # Compact preekbevestiging for iframe embedding
    return preekbevestiging_index()



@app.route('/generate-preekbevestiging', methods=['POST'])
def generate_preekbevestiging():
    from preekbevestiging_generator import generate as gen_doc
    data     = request.get_json(force=True)
    iso_date = data.get('date', '')
    if not iso_date:
        return jsonify({'error': 'no date'}), 400
    taken = _get_takenrooster()
    entry = next((e for e in taken['entries']
                  if e['date'].strftime('%Y-%m-%d') == iso_date), None)
    if not entry:
        return jsonify({'error': 'date not found'}), 404
    d = datetime.strptime(iso_date, '%Y-%m-%d')
    filename = f"Preekbevestiging_{d.strftime('%Y%m%d')}_{entry.get('predikant','').replace(' ','_')}.docx"
    out_path = os.path.join(UPLOAD_DIR, filename)
    songs = data.get('songs', [])
    gen_doc(entry, iso_date, out_path, songs=songs)
    return send_file(out_path, as_attachment=True,
                     download_name=filename,
                     mimetype='application/vnd.openxmlformats-officedocument.wordprocessingml.document')


@app.route('/fetch-liederen', methods=['POST'])
def fetch_liederen():
    from data_sources.email_reader import OutlookCollecteReader
    data     = request.get_json(force=True)
    iso_date = data.get('date', '')
    if not iso_date:
        return jsonify({'error': 'no date'}), 400
    try:
        d = datetime.strptime(iso_date, '%Y-%m-%d')
    except ValueError:
        return jsonify({'error': 'invalid date'}), 400
    try:
        reader = OutlookCollecteReader()
        if not reader.is_authenticated():
            return jsonify({'error': 'not_authenticated', 'songs': ['','','','','','',''], 'not_found': ['Niet ingelogd bij Outlook']}), 200
        result = reader.fetch_liederen(target_date=d)
        return jsonify(result)
    except Exception as e:
        return jsonify({'error': str(e), 'songs': ['','','','','','',''], 'not_found': [str(e)]}), 200


@app.route('/fetch-language', methods=['POST'])
def fetch_language():
    from data_sources.preekroster_scraper import PreekrosterScraper
    data     = request.get_json(force=True)
    iso_date = data.get('date', '')
    if not iso_date:
        return jsonify({'error': 'no date'}), 400
    try:
        d = datetime.strptime(iso_date, '%Y-%m-%d')
    except ValueError:
        return jsonify({'error': 'invalid date'}), 400

    dutch_months_short = ['jan','feb','mrt','apr','mei','jun',
                          'jul','aug','sep','okt','nov','dec']
    date_key = f"{d.day} {dutch_months_short[d.month - 1]}"  # e.g. "17 mei"

    try:
        from datetime import timedelta
        scraper = PreekrosterScraper()
        # Use d - 6 days as mededelingen_date so d always falls inside the window
        roster  = scraper.get_preekroster(mededelingen_date=d - timedelta(days=6))
        for entry in roster.get('am_table', []):
            raw = entry.get('date', '')
            # raw may be "28 jun" or "28 jun (Pinksteren)"
            if raw.startswith(date_key):
                return jsonify({'language': entry.get('language', '')})
    except Exception:
        pass
    return jsonify({'language': ''})


@app.route('/fetch-ole-preekroster', methods=['POST'])
def fetch_ole_preekroster():
    """Fetch OLE preekroster data for a given date - includes location, time, predikant."""
    from data_sources.preekroster_scraper import PreekrosterScraper
    data = request.get_json(force=True)
    iso_date = data.get('date', '')
    if not iso_date:
        return jsonify({'error': 'no date'}), 400
    try:
        d = datetime.strptime(iso_date, '%Y-%m-%d')
    except ValueError:
        return jsonify({'error': 'invalid date'}), 400

    dutch_months_short = ['jan','feb','mrt','apr','mei','jun',
                          'jul','aug','sep','okt','nov','dec']
    date_key = f"{d.day} {dutch_months_short[d.month - 1]}"  # e.g. "17 mei"

    try:
        from datetime import timedelta
        scraper = PreekrosterScraper()
        roster = scraper.get_preekroster(mededelingen_date=d - timedelta(days=6))
        
        # Look for OLE entry matching this date
        for entry in roster.get('ole_table', []):
            raw = entry.get('date', '')
            if raw.startswith(date_key):
                return jsonify({
                    'found': True,
                    'predikant': entry.get('predikant', ''),
                    'location': entry.get('regio', ''),  # AM, DH, TB, etc.
                    'time': entry.get('time', '10.00u'),
                    'language': entry.get('language', ''),
                    'full_date': entry.get('date', '')
                })
        
        return jsonify({
            'found': False,
            'error': 'Geen OLE dienst gevonden voor deze datum in preekroster'
        })
    except Exception as e:
        return jsonify({'error': str(e)}), 500


@app.route('/fetch-knd-thema', methods=['POST'])
def fetch_knd_thema():
    data = request.get_json(force=True)
    date_str = data.get('date', '')
    if not date_str:
        return jsonify({'error': 'no date'}), 400
    try:
        d = datetime.strptime(date_str, '%Y-%m-%d')
    except ValueError:
        return jsonify({'error': 'invalid date'}), 400
    entries = _load_knd_cache()
    for entry in entries:
        if entry['day'] == d.day and entry['month'] == d.month:
            return jsonify({'title': entry['title'], 'verse': entry['verse']})
    return jsonify({'title': '', 'verse': ''})


@app.route('/uploads/<path:filename>')
def serve_upload(filename):
    """Serve files from the uploads directory (for QR image previews)."""
    return send_file(os.path.join(UPLOAD_DIR, filename))


@app.route('/generate', methods=['POST'])
def generate():
    date_str = request.form.get('date')
    if not date_str:
        return jsonify({'error': 'No date selected'}), 400

    selected_date = datetime.strptime(date_str, '%Y-%m-%d')

    try:
        # 1. Get takenrooster entry
        taken = _get_takenrooster()
        entry = None
        for e in taken['entries']:
            if e['date'] == selected_date:
                entry = e
                break
        if entry is None:
            return jsonify({'error': f'No takenrooster entry for {date_str}'}), 404

        # 2. Mededelingen from Dropbox
        reader = DropboxExcelReader()
        meded = reader.get_mededelingen(mededelingen_date=selected_date)
        mededelingen_rows = reader.get_mededelingen_rows(selected_date.year)

        # 3. Birthdays from Scipio
        scipio = ScipioScraper()
        bdays = scipio.get_birthday_list(mededelingen_date=selected_date)

        # 4. Preekroster from GKIN website
        preek = PreekrosterScraper()
        roster = preek.get_preekroster(mededelingen_date=selected_date)

        # 5. Collect user-supplied manual fields from form
        def fv(key): return request.form.get(key, '').strip()

        # Parse activiteiten rows (datum_0, activiteit_0, locatie_0, ...)
        activiteiten = []
        
        # Find all act_datum_N indices
        indices = set()
        for key in request.form.keys():
            if key.startswith('act_datum_'):
                try:
                    idx = int(key.split('_')[-1])
                    indices.add(idx)
                except (ValueError, IndexError):
                    pass
        
        # Sort indices and parse rows
        for idx in sorted(indices):
            row = {
                'datum': fv(f'act_datum_{idx}'),
                'tijd': fv(f'act_tijd_{idx}'),
                'activiteit': fv(f'act_activiteit_{idx}'),
                'olv': fv(f'act_olv_{idx}'),
                'locatie': fv(f'act_locatie_{idx}'),
            }
            if any(row.values()):
                activiteiten.append(row)

        # Handle QR image uploads — prefer file upload, fall back to email-fetched path
        def save_upload(field_name, fallback_field):
            f = request.files.get(field_name)
            if f and f.filename:
                ext = os.path.splitext(secure_filename(f.filename))[1].lower()
                path = os.path.join(UPLOAD_DIR, f'{uuid.uuid4().hex}{ext}')
                f.save(path)
                return path
            # Use email-fetched filename if present
            fname = fv(fallback_field)
            if fname:
                full = os.path.join(UPLOAD_DIR, os.path.basename(fname))
                if os.path.exists(full):
                    return full
            return ''

        user_data = {
            'overdenking_predikant':      fv('overdenking_predikant'),
            'overdenking_thema':          fv('overdenking_thema'),
            'overdenking_schriftlezing':  fv('overdenking_schriftlezing'),
            'overdenking_content':        fv('overdenking_content'),
            'collecte_contant':           fv('collecte_contant'),
            'collecte_bonnen':            fv('collecte_bonnen'),
            'collecte_bank':              fv('collecte_bank'),
            'collecte_tikkie':            fv('collecte_tikkie'),
            'collecte_ole':               fv('collecte_ole'),
            'bezoekers_volwassenen':      fv('bezoekers_volwassenen'),
            'bezoekers_kinderen':         fv('bezoekers_kinderen'),
            'dankoffer_url':              fv('dankoffer_url'),
            'dankoffer_qr':               save_upload('dankoffer_qr_file', 'dankoffer_qr_path'),
            'ole_url':                    fv('ole_url'),
            'ole_qr':                     save_upload('ole_qr_file', 'ole_qr_path'),
            'activiteiten':               activiteiten,
            'opbrengst_entries':          [],  # filled below if email entries were fetched
        }

        # Re-assemble multi-entry opbrengst from hidden JSON field (set by JS after email fetch)
        import json as _json
        opbrengst_json = request.form.get('opbrengst_entries_json', '')
        if opbrengst_json:
            try:
                user_data['opbrengst_entries'] = _json.loads(opbrengst_json)
            except Exception:
                pass

        # 6. Generate bulletin
        gen = BulletinGenerator()
        filepath = gen.generate(selected_date, entry, taken['entries'],
                                meded, bdays, roster, user_data,
                                mededelingen_rows=mededelingen_rows)

        filename = os.path.basename(filepath)
        return send_file(filepath, as_attachment=True, download_name=filename,
                         mimetype='application/vnd.openxmlformats-officedocument.wordprocessingml.document')

    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({'error': str(e)}), 500


@app.route('/generate-voorlees', methods=['POST'])
def generate_voorlees():
    date_str = request.form.get('date')
    if not date_str:
        return jsonify({'error': 'No date selected'}), 400
    selected_date = datetime.strptime(date_str, '%Y-%m-%d')
    try:
        taken = _get_takenrooster()
        entry = None
        for e in taken['entries']:
            if e['date'] == selected_date:
                entry = e
                break
        if entry is None:
            return jsonify({'error': f'Geen rooster gevonden voor {date_str}'}), 404

        reader = DropboxExcelReader()
        meded  = reader.get_mededelingen(mededelingen_date=selected_date, for_voorlezen=True)
        mededelingen_rows = reader.get_mededelingen_rows(selected_date.year)

        def fv(key): return request.form.get(key, '').strip()

        def save_upload_v(field_name, fallback_field):
            f = request.files.get(field_name)
            if f and f.filename:
                ext  = os.path.splitext(secure_filename(f.filename))[1].lower()
                path = os.path.join(UPLOAD_DIR, f'{uuid.uuid4().hex}{ext}')
                f.save(path)
                return path
            fname = fv(fallback_field)
            if fname:
                full = os.path.join(UPLOAD_DIR, os.path.basename(fname))
                if os.path.exists(full):
                    return full
            return ''

        import json as _json
        opbrengst_entries = []
        opbrengst_json = request.form.get('opbrengst_entries_json', '')
        if opbrengst_json:
            try:
                opbrengst_entries = _json.loads(opbrengst_json)
            except Exception:
                pass

        user_data = {
            'collecte_contant':      fv('collecte_contant'),
            'collecte_bonnen':       fv('collecte_bonnen'),
            'collecte_bank':         fv('collecte_bank'),
            'collecte_tikkie':       fv('collecte_tikkie'),
            'collecte_ole':          fv('collecte_ole'),
            'bezoekers_volwassenen': fv('bezoekers_volwassenen'),
            'bezoekers_kinderen':    fv('bezoekers_kinderen'),
            'dankoffer_url':         fv('dankoffer_url'),
            'dankoffer_qr':          save_upload_v('dankoffer_qr_file', 'dankoffer_qr_path'),
            'ole_url':               fv('ole_url'),
            'ole_qr':                save_upload_v('ole_qr_file', 'ole_qr_path'),
            'opbrengst_entries':     opbrengst_entries,
        }

        # Extract welkomstwoord paragraphs from the mededelingen template
        welkom_paras = _extract_welkom_paragraphs(selected_date, entry, meded, taken['entries'])

        gen      = VoorleesGenerator()
        filepath = gen.generate(selected_date, entry, meded, user_data,
                                welkom_paragraphs=welkom_paras,
                                mededelingen_rows=mededelingen_rows)
        filename = os.path.basename(filepath)
        return send_file(filepath, as_attachment=True, download_name=filename,
                         mimetype='application/vnd.openxmlformats-officedocument.wordprocessingml.document')

    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({'error': str(e)}), 500


def _extract_welkom_paragraphs(selected_date: datetime, entry: dict, meded: dict, takenrooster_entries: list = None) -> list:
    """Read the Welkomstwoord paragraphs from the mededelingen Word template."""
    from bulletin_generator import BulletinGenerator, TEMPLATE_PATH
    from docx import Document as _Document
    from datetime import timedelta
    try:
        doc = _Document(TEMPLATE_PATH)
        paras = []
        in_welkom = False
        for p in doc.paragraphs:
            if p.style.name.startswith('Heading') and 'welkomstwoord' in p.text.lower():
                in_welkom = True
                continue
            if in_welkom:
                if p.style.name.startswith('Heading'):
                    break
                txt = p.text.strip()
                if txt:
                    paras.append(txt)
        # Fill in dynamic date/predikant/ovd from the template text
        predikant = entry.get('predikant', '')
        ovd = entry.get('ovd', '')
        opmerking = entry.get('opmerking', '')
        is_ole = 'OLE' in opmerking.upper()
        dutch_months = ['januari','februari','maart','april','mei','juni',
                        'juli','augustus','september','oktober','november','december']
        dutch_days = ['maandag','dinsdag','woensdag','donderdag','vrijdag','zaterdag','zondag']
        date_str = f"{selected_date.day} {dutch_months[selected_date.month-1]} {selected_date.year}"
        day_name = dutch_days[selected_date.weekday()]
        
        print(f"DEBUG _extract_welkom_paragraphs: is_ole={is_ole}, opmerking='{opmerking}'")
        print(f"DEBUG _extract_welkom_paragraphs: Extracted {len(paras)} paragraphs from template:")
        for i, p in enumerate(paras):
            print(f"  {i}: '{p}'")
        
        # Update "Vandaag," line with correct date
        result = []
        for p in paras:
            print(f"DEBUG processing paragraph: '{p}'")
            # Skip hardcoded "Aanstaande..." paragraphs first (before other conditions)
            if p.strip().startswith('Aanstaande'):
                print(f"DEBUG -> Skipping aanstaande paragraph: '{p}'")
                continue  # Skip hardcoded aanstaande paragraphs
            elif 'Vandaag,' in p:
                p = f"Vandaag, {day_name} {date_str}, gaat voor {predikant}. De ouderling van dienst is {ovd}. Als u vragen heeft, kunt u de ouderling van dienst aanspreken."
                print(f"DEBUG -> Updated Vandaag line: '{p}'")
                result.append(p)
            # Update "Online Eredienst" to be dynamic based on is_ole and dienst type
            elif 'Online Eredienst' in p or 'van harte welkom bij deze' in p or 'Eredienst' in p:
                # Extract dienst type from opmerking
                dienst_type = ''
                if opmerking:
                    text = opmerking.split('OLE')[0].strip().rstrip(',').strip()
                    if text:
                        dienst_type = f"{text} "
                
                # Build the service name: "Online Pinksteren Eredienst" or "Pinksteren Eredienst" or "Online Eredienst" or "Eredienst"
                online_prefix = 'Online ' if is_ole else ''
                service_name = f"{online_prefix}{dienst_type}Eredienst"
                
                # Replace any existing Eredienst or Online Eredienst with the dynamic service name
                if 'Online Eredienst' in p:
                    p = p.replace('Online Eredienst', service_name)
                elif 'Eredienst' in p:
                    p = p.replace('Eredienst', service_name)
                print(f"DEBUG -> Updated service name to: '{service_name}', result: '{p}'")
                result.append(p)
            else:
                print(f"DEBUG -> Keeping paragraph as-is: '{p}'")
                result.append(p)
        
        print(f"DEBUG: Final result has {len(result)} paragraphs:")
        for i, p in enumerate(result):
            print(f"  {i}: '{p}'")
        
        # Add upcoming services from takenrooster if available
        if takenrooster_entries:
            sel_date = selected_date.date() if isinstance(selected_date, datetime) else selected_date
            upcoming = []
            for e in takenrooster_entries:
                d = e['date']
                if isinstance(d, datetime):
                    d_date = d.date()
                else:
                    d_date = d
                if sel_date < d_date <= sel_date + timedelta(days=7):
                    upcoming.append(e)
            upcoming.sort(key=lambda e: e['date'])
            
            print(f"DEBUG: Found {len(upcoming)} upcoming services in next 7 days")
            for e in upcoming:
                d = e['date']
                upcoming_day = dutch_days[d.weekday()]
                upcoming_date_str = f"{d.day} {dutch_months[d.month-1]} {d.year}"
                upcoming_predikant = e.get('predikant', '')
                upcoming_opmerking = e.get('opmerking', '')
                
                # Extract dienst type from opmerking
                dienst_type = ''
                if upcoming_opmerking:
                    text = upcoming_opmerking.split('OLE')[0].strip().rstrip(',').strip()
                    if text:
                        dienst_type = f"{text} "
                
                # Check if upcoming service is OLE
                upcoming_is_ole = 'OLE' in upcoming_opmerking.upper()
                online_prefix = 'Online ' if upcoming_is_ole else ''
                
                aanstaande_line = f"Aanstaande {upcoming_day} {upcoming_date_str}, hoopt in de {online_prefix}{dienst_type}Eredienst in Amstelveen voor te gaan, {upcoming_predikant}. Aanvang is om 10:30 uur."
                print(f"DEBUG: Adding aanstaande line: '{aanstaande_line}'")
                result.append(aanstaande_line)
        
        return result
    except Exception:
        return []


@app.route('/get-mededelingen', methods=['POST'])
def get_mededelingen_data():
    """Fetch mededelingen for a date; load activities from the year tab of the Excel file."""
    date_str = request.form.get('date')
    if not date_str:
        return jsonify({'error': 'No date'}), 400
    selected_date = datetime.strptime(date_str, '%Y-%m-%d')
    try:
        reader = DropboxExcelReader()
        meded = reader.get_mededelingen(mededelingen_date=selected_date)
        activities = reader.get_activiteiten_kalender(mededelingen_date=selected_date)
        return jsonify({
            'regionale_nl': meded.get('regionale_nl', ''),
            'landelijke_nl': meded.get('landelijke_nl', ''),
            'activities': activities,
        })
    except Exception as e:
        return jsonify({'error': str(e)}), 500


def _parse_activities_from_mededelingen(meded: dict, selected_date: datetime = None) -> list:
    """Parse activity rows from regionale + landelijke mededelingen blocks.

    Scans each paragraph block for Dutch date mentions (e.g. '21 juni', 'zondag 24 mei 2026').
    Each block that contains a date becomes one activity row.
    """
    import re

    MONTHS = r'(?:januari|februari|maart|april|mei|juni|juli|augustus|september|oktober|november|december|jan|feb|mrt|apr|jun|jul|aug|sep|okt|nov|dec)'
    DAYS   = r'(?:maandag|dinsdag|woensdag|donderdag|vrijdag|zaterdag|zondag|ma|di|wo|do|vr|za|zo)'

    # Matches: optional day-name, day-number, month-name, optional year
    date_pat = re.compile(
        rf'(?:{DAYS}\s+)?(\d{{1,2}}\s+{MONTHS}\w*(?:\s+\d{{4}})?)',
        re.IGNORECASE
    )
    # Matches time like "10.30 uur" or "10:30 uur"
    time_pat = re.compile(r'\b(\d{1,2}[:.]\d{2})\s*uur\b', re.IGNORECASE)
    # Matches "o.l.v. Name", "onder leiding van Name", "geleid door Name", "waarin Name voorgaat"
    # Stop at: " op [weekday/date]", " voorgaat", " spreekt", " zal", comma, newline
    olv_pat  = re.compile(
        r'(?:o\.?l\.?v\.?|onder leiding van|geleid door|waarbij\s+|waarin\s+)'
        r'(.*?)'
        r'(?=\s+(?:voorgaat|spreekt|zal\b|op\s+(?:zondag|maandag|dinsdag|woensdag|donderdag|vrijdag|zaterdag|\d))|[,\n]|$)',
        re.IGNORECASE
    )
    # Location: "in VenueName Number" or "te City" — require uppercase start to avoid "in rouw", "bijwonen"
    loc_pat  = re.compile(
        r'(?:\bin\s+([A-Z][A-Za-zÀ-ÿ\s]+\s+\d+)'  # "in Bouwerij 52" — uppercase start
        r'|\bte\s+([A-Z][A-Za-zÀ-ÿ\s]{2,20}?)(?=[,.\n ]|$))'  # "te Den Haag"
    )

    # Keywords that indicate a block is NOT a scheduled activity
    SKIP_KEYWORDS = re.compile(
        r'\b(overlijden|uitvaart|geboren|condoleance|in rouw|bijzondere gelegenheid|leden in)\b',
        re.IGNORECASE
    )

    activities = []
    sources = [meded.get('regionale_nl', ''), meded.get('landelijke_nl', '')]

    for source in sources:
        blocks = [b.strip() for b in source.split('\n\n') if b.strip()]
        for block in blocks:
            # Skip obituaries and non-activity blocks
            if SKIP_KEYWORDS.search(block):
                continue

            flat = ' '.join(block.split('\n'))

            dm = date_pat.search(flat)
            if not dm:
                continue

            datum = re.sub(r'\s+\d{4}$', '', dm.group(1).strip())
            # Shorten month names to 3-letter abbreviations: "juni" → "jun", "maart" → "mrt"
            MONTH_ABBR = {'januari':'jan','februari':'feb','maart':'mrt','april':'apr',
                          'juni':'jun','juli':'jul','augustus':'aug','september':'sep',
                          'oktober':'okt','november':'nov','december':'dec'}
            for full, abbr in MONTH_ABBR.items():
                datum = re.sub(rf'\b{full}\b', abbr, datum, flags=re.IGNORECASE)

            # Filter out dates in the past relative to selected_date
            if selected_date:
                MONTH_NUM = {'jan':1,'feb':2,'mrt':3,'mar':3,'apr':4,'mei':5,'jun':6,
                             'jul':7,'aug':8,'sep':9,'okt':10,'nov':11,'dec':12}
                dm2 = re.match(r'(\d{1,2})\s+(\w+)', datum)
                if dm2:
                    try:
                        day = int(dm2.group(1))
                        mon = MONTH_NUM.get(dm2.group(2).lower()[:3], 0)
                        yr  = selected_date.year
                        act_date = datetime(yr, mon, day) if mon else None
                        if act_date and act_date.date() < selected_date.date():
                            continue
                    except Exception:
                        pass

            # Time
            tm = time_pat.search(flat)
            tijd = tm.group(1).replace('.', ':') if tm else ''

            # o.l.v.
            ovm = olv_pat.search(flat)
            if ovm:
                raw_olv = ovm.group(1).strip()
                # Replace abbreviation dots temporarily (titles + single/double initials)
                raw_olv = re.sub(r'\b(ds|br|zr|dr|drs|mr|ir|prof)\.\s*', r'\1___', raw_olv, flags=re.IGNORECASE)
                raw_olv = re.sub(r'\b([A-Z])\.\s*', r'\1___', raw_olv)  # initials like S.M.
                raw_olv = re.split(r',|\.\s+', raw_olv)[0]
                raw_olv = raw_olv.replace('___', '. ').strip().rstrip('–- ').strip()
                olv = raw_olv
            else:
                olv = ''

            # Activity name: first line heading
            first_line = block.split('\n')[0].strip().rstrip(':–-').strip()
            activiteit = first_line

            # Location: prefer "in StreetName Number" then "te City"
            locatie = ''
            for lm in loc_pat.finditer(flat):
                cand = (lm.group(1) or lm.group(2) or '').strip().rstrip('.,')
                # Only keep short, clean strings
                if cand and len(cand) <= 30:
                    locatie = cand
                    break

            activities.append({
                'datum': datum,
                'tijd': tijd,
                'activiteit': activiteit,
                'olv': olv,
                'locatie': locatie,
            })

    return activities


@app.route('/fetch-email-collecte', methods=['POST'])
def fetch_email_collecte():
    """Fetch collecte URLs, QR images and amounts from recent Outlook emails."""
    try:
        reader = OutlookCollecteReader()
        if not reader.is_authenticated():
            return jsonify({
                'error': 'login_required',
                'message': 'Nog niet ingelogd bij Outlook. Klik op "Inloggen bij Outlook" eerst.'
            }), 401
        # Parse selected date from request
        date_str = request.json.get('date', '') if request.is_json else ''
        target_date = None
        if date_str:
            try:
                target_date = datetime.strptime(date_str, '%Y-%m-%d')
            except ValueError:
                pass
        data = reader.fetch_collecte_data(target_date=target_date, since_days=60)
        return jsonify(data)
    except Exception as e:
        import traceback; traceback.print_exc()
        return jsonify({'error': str(e)}), 500


@app.route('/fetch-wa-attachments', methods=['POST'])
@_password_required
def fetch_wa_attachments():
    """Fetch Liturgie and Mededelingen PDF attachments from email for WA-Dienst download buttons."""
    try:
        reader = OutlookCollecteReader()
        if not reader.is_authenticated():
            return jsonify({'error': 'login_required',
                            'message': 'Nog niet ingelogd bij Outlook.'}), 401
        date_str = request.json.get('date', '') if request.is_json else ''
        target_date = None
        if date_str:
            try:
                target_date = datetime.strptime(date_str, '%Y-%m-%d')
            except ValueError:
                pass
        data = reader.fetch_wa_attachments(target_date=target_date, since_days=60)
        # Convert filenames to download URLs
        if data.get('liturgie_filename'):
            data['liturgie_url'] = f"/uploads/{data['liturgie_filename']}"
        if data.get('mededelingen_filename'):
            data['mededelingen_url'] = f"/uploads/{data['mededelingen_filename']}"
        return jsonify(data)
    except Exception as e:
        import traceback; traceback.print_exc()
        return jsonify({'error': str(e)}), 500


@app.route('/fetch-email-overdenking', methods=['POST'])
def fetch_email_overdenking():
    """Fetch overdenking content from scriba email attachment."""
    try:
        reader = OutlookCollecteReader()
        if not reader.is_authenticated():
            return jsonify({'error': 'login_required'}), 401
        date_str = request.json.get('date', '') if request.is_json else ''
        target_date = None
        if date_str:
            try:
                target_date = datetime.strptime(date_str, '%Y-%m-%d')
            except ValueError:
                pass
        data = reader.fetch_overdenking(target_date=target_date, since_days=14)
        return jsonify(data)
    except Exception as e:
        import traceback; traceback.print_exc()
        return jsonify({'error': str(e)}), 500


@app.route('/fetch-email-opbrengst', methods=['POST'])
def fetch_email_opbrengst():
    """Fetch collecte opbrengsten amounts and bezoekers from Outlook emails."""
    try:
        reader = OutlookCollecteReader()
        if not reader.is_authenticated():
            return jsonify({'error': 'login_required'}), 401
        date_str = request.json.get('date', '') if request.is_json else ''
        target_date = None
        if date_str:
            try:
                target_date = datetime.strptime(date_str, '%Y-%m-%d')
            except ValueError:
                pass
        data = reader.fetch_opbrengst_data(target_date=target_date, since_days=7)
        return jsonify(data)
    except Exception as e:
        import traceback; traceback.print_exc()
        return jsonify({'error': str(e)}), 500


@app.route('/email-login-start', methods=['POST'])
def email_login_start():
    """Start device-code OAuth2 flow; returns user_code and verification_uri."""
    try:
        reader = OutlookCollecteReader()
        flow   = reader.start_device_flow()
        return jsonify(flow)
    except Exception as e:
        return jsonify({'error': str(e)}), 500


@app.route('/email-login-complete', methods=['POST'])
def email_login_complete():
    """Poll for completed device-code login."""
    try:
        reader  = OutlookCollecteReader()
        success = reader.complete_device_flow()
        if success:
            return jsonify({'status': 'ok'})
        return jsonify({'status': 'pending'}), 202
    except Exception as e:
        return jsonify({'error': str(e)}), 500


@app.route('/email-auth-status', methods=['GET'])
def email_auth_status():
    """Check whether a valid Outlook token is already cached."""
    try:
        reader = OutlookCollecteReader()
        return jsonify({'authenticated': reader.is_authenticated()})
    except Exception as e:
        return jsonify({'authenticated': False, 'error': str(e)})


@app.route('/email-token-export', methods=['GET'])
def email_token_export():
    """Export current MSAL token cache as JSON string."""
    try:
        token_json = get_token_cache_json()
        if not token_json or token_json == '{}':
            return jsonify({'error': 'Geen token gevonden — log eerst in bij Outlook.'}), 404
        return jsonify({'token_cache': token_json,
                        'instructions': 'Gebruik /email-token-download voor een schoon tekstbestand.'})
    except Exception as e:
        return jsonify({'error': str(e)}), 500


@app.route('/email-token-download', methods=['GET'])
def email_token_download():
    """Download the raw MSAL token cache as a plain .txt file.
    Open the file and paste its entire contents into Railway > Variables > MSAL_TOKEN_CACHE.
    """
    try:
        from flask import Response
        token_json = get_token_cache_json()
        if not token_json or token_json == '{}':
            return jsonify({'error': 'Geen token gevonden — log eerst in bij Outlook.'}), 404
        return Response(
            token_json,
            mimetype='text/plain',
            headers={'Content-Disposition': 'attachment; filename=msal_token_cache.txt'}
        )
    except Exception as e:
        return jsonify({'error': str(e)}), 500


@app.route('/refresh-dates', methods=['POST'])
def refresh_dates():
    """Force refresh of takenrooster cache."""
    global _takenrooster_cache, _takenrooster_cache_ts
    _takenrooster_cache = None
    _takenrooster_cache_ts = 0
    return jsonify({'status': 'ok'})


# ---------------------------------------------------------------------------
# Liturgie routes
# ---------------------------------------------------------------------------

_LITURGIE_BASE    = os.path.dirname(__file__)
_LITURGIE_CACHE   = os.path.join(_LITURGIE_BASE, 'bible_cache')
_LITURGIE_LOGO    = os.path.join(_LITURGIE_BASE, 'logo.png')
_LITURGIE_PHONE   = os.path.join(_LITURGIE_BASE, 'telephone.gif')
_LITURGIE_INTRO   = os.path.join(_LITURGIE_BASE, 'intro_slide.png')
_LITURGIE_INTRO_GIF = os.path.join(_LITURGIE_BASE, 'AVG_animated.gif')
_LITURGIE_LOCK    = threading.Lock()
_LITURGIE_FILE_LOCKS: dict = {}

DROPBOX_APP_KEY_L      = os.getenv('DROPBOX_APP_KEY', '')
DROPBOX_APP_SECRET_L   = os.getenv('DROPBOX_APP_SECRET', '')
DROPBOX_REFRESH_L      = os.getenv('DROPBOX_REFRESH_TOKEN', '')
BIBLE_DROPBOX_PATH     = '/working folder/bible'
LOGO_DROPBOX_PATH_L    = '/working folder/logo.png'
PHONE_DROPBOX_PATH_L   = '/working folder/telephone.gif'
INTRO_DROPBOX_PATH_L   = '/working folder/AVG_animated.gif'


def _get_dbx_liturgie():
    import dropbox
    if os.environ.get('STORAGE_BACKEND', 'dropbox') == 'sharepoint':
        from data_sources.graph_client import GraphDrive
        return GraphDrive()
    return dropbox.Dropbox(
        oauth2_refresh_token=DROPBOX_REFRESH_L,
        app_key=DROPBOX_APP_KEY_L,
        app_secret=DROPBOX_APP_SECRET_L,
    )


def _is_file_entry(entry):
    """True for Dropbox FileMetadata and GraphEntry files (not folders)."""
    if entry.__class__.__module__.startswith('dropbox.'):
        return isinstance(entry, dropbox.files.FileMetadata)
    return not getattr(entry, 'is_folder', False)


def _find_dankoffer_row(ws):
    """Row in the liturgy workbook whose column-A label is 'Dankoffer'
    (falls back to the legacy fixed row 21 if not found)."""
    for r in range(1, ws.max_row + 1):
        v = str(ws.cell(row=r, column=1).value or '').strip().lower()
        if v == 'dankoffer':
            return r
    return 21


def _find_readings_header_row(ws, dankoffer_row):
    """Header row (Boek | H.s. | Vers van | ...) above the Dankoffer row."""
    for r in range(dankoffer_row - 1, max(0, dankoffer_row - 12), -1):
        v = str(ws.cell(row=r, column=2).value or '').strip().lower()
        if v == 'boek':
            return r
    return max(1, dankoffer_row - 6)


def _find_label_row(ws, label):
    """Row in the liturgy workbook whose column-A label matches `label`
    (None if not found). Templates may insert rows, so never hardcode."""
    want = label.strip().lower()
    for r in range(1, ws.max_row + 1):
        v = str(ws.cell(row=r, column=1).value or '').strip().lower()
        if v == want:
            return r
    return None


def _duty_row(ws, label, fallback):
    """Label-driven row for a duty field, falling back to the legacy fixed row."""
    return _find_label_row(ws, label) or fallback


def _clear_orphan_value(ws, label_row, legacy_row, col=2):
    """After a row shift, the old hardcoded write may have left a value one row
    above its label. Clear it when the legacy row has no label of its own."""
    if legacy_row and label_row and legacy_row != label_row:
        lbl = str(ws.cell(row=legacy_row, column=1).value or '').strip()
        if not lbl:
            ws.cell(row=legacy_row, column=col).value = None


WORKING_FOLDER = '/working folder/file mingguan'
WORKING_FILE_PATH = f'{WORKING_FOLDER}/Main Liturgy file.xlsx'
MAIN_LITURGY_PATTERN = re.compile(r'^Main Liturgy file(?: (\d{8}))?\.xlsx$', re.IGNORECASE)


def _list_main_liturgy_files(dbx=None):
    """Return a sorted list of Main Liturgy file versions in the working folder.
    Ordered newest-first by the YYYYMMDD suffix; the un-dated fallback is last."""
    if dbx is None:
        try:
            dbx = _get_dbx_liturgie()
        except Exception:
            return []
    try:
        result = dbx.files_list_folder(WORKING_FOLDER, include_non_downloadable_files=False)
        print(f"[Liturgie] folder listing: {[e.name for e in result.entries]}")
    except Exception:
        return []
    files = []
    for entry in result.entries:
        if not _is_file_entry(entry):
            continue
        name = os.path.basename(entry.path_lower or '')
        match = MAIN_LITURGY_PATTERN.match(name)
        if match:
            date_suffix = match.group(1) or '00000000'
            files.append({'name': name, 'path': entry.path_display or f'{WORKING_FOLDER}/{name}', 'suffix': date_suffix})
    # Newest dated first, fallback '00000000' last
    files.sort(key=lambda x: x['suffix'], reverse=True)
    return files


def _resolve_main_liturgy_path(dbx=None, requested=None):
    """Return the Dropbox path to use for a Main Liturgy file.
    If requested is provided and exists, use it; otherwise pick the latest
    dated version; finally fall back to WORKING_FILE_PATH."""
    if requested:
        # Allow both file name and full path; make sure it's in the working folder
        name = os.path.basename(requested)
        if MAIN_LITURGY_PATTERN.match(name):
            return f'{WORKING_FOLDER}/{name}'
    files = _list_main_liturgy_files(dbx)
    if files:
        return files[0]['path']
    return WORKING_FILE_PATH


PREEK_PATTERN = re.compile(r'^Preek.*\.docx$', re.IGNORECASE)
PREEK_DEFAULT = f'{WORKING_FOLDER}/Preek.docx'


def _list_preek_files(dbx=None):
    """Return a sorted list of Preek*.docx files in the working folder.
    Files with an YYYYMMDD date in the name are sorted newest-first."""
    if dbx is None:
        try:
            dbx = _get_dbx_liturgie()
        except Exception:
            return []
    try:
        result = dbx.files_list_folder(WORKING_FOLDER, include_non_downloadable_files=False)
    except Exception:
        return []
    files = []
    for entry in result.entries:
        if not _is_file_entry(entry):
            continue
        name = os.path.basename(entry.path_lower or '')
        if PREEK_PATTERN.match(name):
            date_m = re.search(r'(\d{4})(\d{2})(\d{2})', name)
            date_key = date_m.group(0) if date_m else '00000000'
            files.append({'name': name, 'path': entry.path_display or f'{WORKING_FOLDER}/{name}', 'date_key': date_key})
    # Newest-first; undated / fallback last
    files.sort(key=lambda x: x['date_key'], reverse=True)
    return files


def _resolve_preek_path(dbx=None, requested=None):
    """Return the Dropbox path to use for a Preek file.
    If requested matches the pattern, use it; otherwise pick the latest
    Preek*.docx; finally fall back to PREEK_DEFAULT."""
    if requested:
        name = os.path.basename(requested)
        if PREEK_PATTERN.match(name):
            return f'{WORKING_FOLDER}/{name}'
    files = _list_preek_files(dbx)
    if files:
        return files[0]['path']
    return PREEK_DEFAULT


def _ensure_liturgie_file(remote_path: str, local_path: str):
    """Download a single file from Dropbox if not cached locally."""
    if os.path.exists(local_path):
        return
    try:
        dbx = _get_dbx_liturgie()
        _, resp = dbx.files_download(remote_path)
        os.makedirs(os.path.dirname(local_path), exist_ok=True)
        with open(local_path, 'wb') as f:
            f.write(resp.content)
    except Exception as e:
        print(f'Warning: could not download {remote_path}: {e}')


def _ensure_bible_file(filename: str):
    """Download a single bible chapter file from Dropbox on demand."""
    os.makedirs(_LITURGIE_CACHE, exist_ok=True)
    local_path = os.path.join(_LITURGIE_CACHE, filename)
    if os.path.exists(local_path):
        return
    with _LITURGIE_LOCK:
        if filename not in _LITURGIE_FILE_LOCKS:
            _LITURGIE_FILE_LOCKS[filename] = threading.Lock()
    with _LITURGIE_FILE_LOCKS[filename]:
        if os.path.exists(local_path):
            return
        dbx = _get_dbx_liturgie()
        dropbox_path = f'{BIBLE_DROPBOX_PATH}/{filename}'
        try:
            _, resp = dbx.files_download(dropbox_path)
            with open(local_path, 'wb') as f:
                f.write(resp.content)
        except Exception as e:
            raise FileNotFoundError(f'Bijbelbestand niet gevonden in Dropbox: {filename} ({e})')


def _run_liturgi(excel_bytes: bytes, preek_bytes, work_dir: str,
                 include_mededelingen=False, mededelingen_language=None) -> dict:
    warnings = []
    _ensure_liturgie_file(LOGO_DROPBOX_PATH_L, _LITURGIE_LOGO)
    _ensure_liturgie_file(PHONE_DROPBOX_PATH_L, _LITURGIE_PHONE)
    os.makedirs(_LITURGIE_CACHE, exist_ok=True)

    file_mingguan = os.path.join(work_dir, 'file mingguan')
    os.makedirs(file_mingguan, exist_ok=True)

    with open(os.path.join(file_mingguan, 'Main Liturgy file.xlsx'), 'wb') as f:
        f.write(excel_bytes)
    if preek_bytes:
        with open(os.path.join(file_mingguan, 'Preek.docx'), 'wb') as f:
            f.write(preek_bytes)

    service_date = None
    try:
        from io import BytesIO as _BytesIO
        import openpyxl
        wb = openpyxl.load_workbook(_BytesIO(excel_bytes), data_only=True)
        ws = wb['Data'] if 'Data' in wb.sheetnames else wb.active
        date_val = ws.cell(row=3, column=2).value
        if date_val:
            if isinstance(date_val, datetime):
                service_date = date_val
            else:
                try:
                    service_date = datetime.strptime(str(date_val), '%d-%m-%Y') if '-' in str(date_val) else datetime.strptime(str(date_val), '%Y-%m-%d')
                except ValueError:
                    service_date = None
    except Exception as e:
        print(f'[Liturgi] Could not parse service date from Excel: {e}')

    # Try to retrieve the Tikkie QR image from the same email source as the Tikkie URL
    try:
        from data_sources.email_reader import OutlookCollecteReader

        if service_date:
            reader = OutlookCollecteReader()
            if reader.is_authenticated():
                email_data = reader.fetch_collecte_data(target_date=service_date, since_days=60)
                qr_b64_data = email_data.get('dankoffer_qr_b64', '')
                if qr_b64_data and qr_b64_data.startswith('data:'):
                    import base64 as _base64
                    header, _, b64 = qr_b64_data.partition(',')
                    ext = '.png'
                    if 'image/jpeg' in header or 'jpg' in header:
                        ext = '.jpg'
                    elif 'image/gif' in header:
                        ext = '.gif'
                    qr_path = os.path.join(file_mingguan, f'dankoffer_qr{ext}')
                    with open(qr_path, 'wb') as f:
                        f.write(_base64.b64decode(b64))
                    print(f'[Liturgi] Saved Tikkie QR image to {qr_path}')
    except Exception as e:
        print(f'[Liturgi] Could not retrieve Tikkie QR image from email: {e}')

    # Look up the takenrooster entry once (used for mededelingen and OLE detection)
    entry = None
    if service_date:
        try:
            taken = _get_takenrooster()
            entry = next((
                e for e in taken.get('entries', [])
                if e.get('date') and e['date'].date() == service_date.date()
            ), None)
            if not entry:
                warnings.append(f'Geen takenrooster entry gevonden voor {service_date.date()}.')
        except Exception as e:
            print(f'[Liturgi] Could not load takenrooster: {e}')

    # Fetch collecte opbrengst amounts of the previous service for the dankoffer table
    try:
        from data_sources.email_reader import OutlookCollecteReader

        if service_date:
            reader = OutlookCollecteReader()
            if reader.is_authenticated():
                data = reader.fetch_opbrengst_data(target_date=service_date, since_days=7)
                entries = data.get('entries', [])
                chosen = next((e for e in reversed(entries) if e.get('type') == 'regulier'),
                              entries[-1] if entries else None)
                if chosen:
                    opbrengst = {
                        'service_date': chosen.get('service_date', ''),
                        'collecte_contant': chosen.get('collecte_contant', ''),
                        'collecte_bonnen': chosen.get('collecte_bonnen', ''),
                        'collecte_bank': chosen.get('collecte_bank', ''),
                        'collecte_tikkie': chosen.get('collecte_tikkie', ''),
                        'collecte_ole': chosen.get('collecte_ole', ''),
                        'bezoekers_volwassenen': chosen.get('bezoekers_volwassenen', ''),
                        'bezoekers_kinderen': chosen.get('bezoekers_kinderen', ''),
                        'extra_items': chosen.get('extra_items', []),
                    }
                    with open(os.path.join(work_dir, 'opbrengst.json'), 'w', encoding='utf-8') as f:
                        json.dump(opbrengst, f, ensure_ascii=False, indent=2)
                    print(f"[Liturgi] Prepared collecte opbrengst for {opbrengst['service_date']}")
                else:
                    warnings.append('Geen collecte opbrengst e-mail gevonden; bedragen blijven leeg.')
    except Exception as e:
        warnings.append(f'Kon collecte opbrengst niet ophalen: {e}')
        print(f'[Liturgi] Could not retrieve collecte opbrengst from email: {e}')

    # Prepare mededelingen data for LiturgieP if requested
    if include_mededelingen:
        if not service_date:
            warnings.append('Kon geen dienstdatum uit de Excel halen; mededelingen worden niet toegevoegd.')
        elif mededelingen_language not in ('nl', 'id'):
            warnings.append('Geen geldige mededelingentaal ontvangen; mededelingen worden niet toegevoegd.')
        elif not entry:
            warnings.append(f'Geen takenrooster entry gevonden voor {service_date.date()}; mededelingen worden niet toegevoegd.')
        else:
            try:
                reader = DropboxExcelReader()
                meded = reader.get_mededelingen(mededelingen_date=service_date, for_voorlezen=True)
                mededelingen_rows = reader.get_mededelingen_rows(service_date.year)
                image_map = {}
                for row in mededelingen_rows:
                    title = (row.get('nl_title', '') or '').strip()
                    paths = [img['path'] for img in (row.get('images') or []) if img and img.get('path')]
                    if not paths and row.get('image_path'):
                        paths = [row['image_path']]
                    if title and paths:
                        image_map[title] = paths
                welkom_paras = _extract_welkom_paragraphs(service_date, entry, meded, taken.get('entries'))
                gen = VoorleesGenerator()
                nl_welkom, id_welkom = gen.build_welkom_texts(service_date, entry, welkom_paras)

                def _build_section(section_type, title_nl, title_id, nl_raw, id_raw):
                    nl_blocks = parse_meded_blocks(nl_raw)
                    id_blocks = align_id_blocks(nl_blocks, parse_meded_blocks(id_raw))
                    items = []
                    for nb, ib in zip(nl_blocks, id_blocks):
                        nl_text = '\n'.join(p for p in [nb.get('heading', ''), nb.get('body', '')] if p)
                        id_text = '\n'.join(p for p in [ib.get('heading', ''), ib.get('body', '')] if p)
                        item = {'nl': nl_text, 'id': id_text}
                        img_paths = image_map.get((nb.get('heading') or '').strip())
                        if img_paths:
                            item['images'] = img_paths
                        items.append(item)
                    return {'type': section_type, 'title': {'nl': title_nl, 'id': title_id}, 'items': items}

                mededelingen_data = {
                    'language': mededelingen_language,
                    'date': service_date.strftime('%Y-%m-%d'),
                    'sections': [
                        {
                            'type': 'welkom',
                            'title': {'nl': 'Welkomstwoord', 'id': 'Kata Sambutan'},
                            'items': [{'nl': nl_welkom, 'id': id_welkom}],
                        },
                        _build_section('regionale', 'Regionale Mededelingen', 'Pengumuman Regional',
                                       meded.get('regionale_nl', ''), meded.get('regionale_id', '')),
                        _build_section('landelijke', 'Landelijke Mededelingen', 'Pengumuman Nasional',
                                       meded.get('landelijke_nl', ''), meded.get('landelijke_id', '')),
                    ],
                }
                with open(os.path.join(work_dir, 'mededelingen.json'), 'w', encoding='utf-8') as f:
                    json.dump(mededelingen_data, f, ensure_ascii=False, indent=2)
                print(f'[Liturgi] Prepared mededelingen data for {service_date}')
            except Exception as e:
                warning_msg = f'Kon mededelingen niet voorbereiden: {e}'
                warnings.append(warning_msg)
                print(f'[Liturgi] {warning_msg}')
                import traceback
                traceback.print_exc()

    # Write a small service-info file for slide 2 and other unconditional slides
    try:
        is_ole = 'OLE' in str(entry.get('opmerking', '')).upper() if entry else False
        dienst_info = {
            'is_ole': is_ole,
            'opmerking': str(entry.get('opmerking', '')).strip() if entry else '',
            'mededelingen_language': mededelingen_language or '',
        }
        with open(os.path.join(work_dir, 'dienst.json'), 'w', encoding='utf-8') as f:
            json.dump(dienst_info, f, ensure_ascii=False, indent=2)
        print(f'[Liturgi] Dienst info: OLE={is_ole}')
    except Exception as e:
        warnings.append(f'Kon dienstinformatie niet opslaan: {e}')
        print(f'[Liturgi] Could not save dienst info: {e}')

    _ensure_liturgie_file(INTRO_DROPBOX_PATH_L, _LITURGIE_INTRO_GIF)
    for name, src in [('bible', _LITURGIE_CACHE), ('logo.png', _LITURGIE_LOGO), ('telephone.gif', _LITURGIE_PHONE), ('intro_slide.png', _LITURGIE_INTRO), ('AVG_animated.gif', _LITURGIE_INTRO_GIF)]:
        link = os.path.join(work_dir, name)
        if not os.path.exists(link) and os.path.exists(src):
            os.symlink(src, link)

    src_path = os.path.join(_LITURGIE_BASE, 'liturgi_core.py')
    with open(src_path, 'r', encoding='utf-8') as fh:
        patched = fh.read().replace(
            'dir_path = os.path.dirname(os.path.realpath(__file__))',
            f'dir_path = {repr(work_dir)}'
        )

    ns = {
        '__file__': src_path,
        '__name__': '__liturgi_run__',
        '__builtins__': builtins,
        '_ensure_bible_file': _ensure_bible_file,
    }
    try:
        exec(compile(patched, src_path, 'exec'), ns)
    except SystemExit:
        pass

    result = {}
    for fname in os.listdir(file_mingguan):
        if fname.startswith('LiturgieA') and fname.endswith('.docx'):
            result['liturgieA'] = os.path.join(file_mingguan, fname)
            result['liturgieA_name'] = fname
        elif fname.startswith('LiturgieB') and fname.endswith('.docx'):
            result['liturgieB'] = os.path.join(file_mingguan, fname)
            result['liturgieB_name'] = fname
        elif fname.startswith('LiturgieP') and fname.endswith('.pptx'):
            result['liturgieP'] = os.path.join(file_mingguan, fname)
            result['liturgieP_name'] = fname
    result['warnings'] = warnings
    result['summary'] = ns.get('LITURGI_SUMMARY') or {}
    return result


@app.route('/liturgie')
def liturgie_index():
    template = 'liturgie-iframe.html' if request.path == '/liturgie-iframe' else 'liturgie.html'
    return render_template(template)


@app.route('/liturgie-iframe')
@_password_required
def liturgie_iframe():
    # Compact liturgie generator for iframe embedding
    return liturgie_index()


PREEK_DROPBOX_PATH = '/working folder/file mingguan/Preek.docx'


@app.route('/liturgie/list-main-files', methods=['GET'])
def liturgie_list_main_files():
    dbx = _get_dbx_liturgie()
    return jsonify({'files': _list_main_liturgy_files(dbx)})


@app.route('/liturgie/list-preek-files', methods=['GET'])
def liturgie_list_preek_files():
    dbx = _get_dbx_liturgie()
    return jsonify({'files': _list_preek_files(dbx)})


@app.route('/liturgie/generate', methods=['POST'])
def liturgie_generate():
    print(f"[liturgie generate] Starting generation")
    excel_source = request.form.get('excel_source', 'upload')
    preek_source = request.form.get('preek_source', 'upload')
    want_a = request.form.get('want_a', '1') == '1'
    want_b = request.form.get('want_b', '1') == '1'
    want_p = request.form.get('want_p', '1') == '1'
    include_mededelingen = request.form.get('include_mededelingen', '0') == '1'
    mededelingen_language = request.form.get('mededelingen_lang', 'nl') if include_mededelingen else None
    print(f"[liturgie generate] excel_source={excel_source}, preek_source={preek_source}, want_a={want_a}, want_b={want_b}, want_p={want_p}, include_mededelingen={include_mededelingen}")

    # Get Excel bytes
    if excel_source == 'dropbox':
        try:
            dbx = _get_dbx_liturgie()
            main_file_path = _resolve_main_liturgy_path(dbx, request.form.get('main_file'))
            _, resp = dbx.files_download(main_file_path)
            excel_bytes = resp.content
        except Exception as e:
            return jsonify({'error': f'Kon Main Liturgy file niet laden van Dropbox: {e}'}), 500
    else:
        excel_file = request.files.get('excel_file')
        if not excel_file or not excel_file.filename:
            return jsonify({'error': 'Excel bestand is verplicht.'}), 400
        excel_bytes = excel_file.read()

    # Get Preek bytes
    if preek_source == 'dropbox':
        try:
            dbx = _get_dbx_liturgie()
            preek_path = _resolve_preek_path(dbx, request.form.get('preek_file'))
            _, resp = dbx.files_download(preek_path)
            preek_bytes = resp.content
        except Exception as e:
            preek_bytes = None  # Preek is optional, continue without it
            print(f'[Generate] Could not load Preek.docx from Dropbox: {e}')
    else:
        preek_file = request.files.get('preek_file')
        preek_bytes = preek_file.read() if preek_file and preek_file.filename else None

    work_dir = tempfile.mkdtemp(prefix='liturgi_')
    try:
        result = _run_liturgi(excel_bytes, preek_bytes, work_dir,
                              include_mededelingen=include_mededelingen,
                              mededelingen_language=mededelingen_language)
        if not result:
            return jsonify({'error': 'Geen output bestanden gegenereerd.'}), 500

        files_out = []
        for key, want in [('liturgieA', want_a), ('liturgieB', want_b), ('liturgieP', want_p)]:
            if want and key in result:
                with open(result[key], 'rb') as fh:
                    files_out.append({'name': result[f'{key}_name'], 'data': base64.b64encode(fh.read()).decode('ascii')})

        if not files_out:
            return jsonify({'error': 'Geen geselecteerde bestanden gevonden in output.'}), 500
        return jsonify({'files': files_out,
                        'warnings': result.get('warnings', []),
                        'summary': result.get('summary', {})})

    except Exception as e:
        traceback.print_exc()
        print(f"[liturgie generate] Exception: {e}")
        return jsonify({'error': str(e)}), 500
    finally:
        shutil.rmtree(work_dir, ignore_errors=True)


# ---------------------------------------------------------------------------
# Liturgie Auto-fill Endpoint
# ---------------------------------------------------------------------------

DANKOFFER_DROPBOX_PATH = '/working folder/Dankoffer.xlsx'

def _get_dankoffer_verse(dbx, service_date: datetime, mark_as_used: bool = True) -> Optional[Dict]:
    """
    Read Dankoffer.xlsx from Dropbox and return the next available verse.

    Expected Dankoffer.xlsx format:
    - Column A: Bible verse reference (e.g., "Psalmen 50:14-15")
    - Column B: Bible text (the actual verse content)
    - Column C: Date Used (blank = not used yet, or shows date when used)

    Logic:
    1. Find the first row where Column C (Date Used) is blank/empty
    2. Return that verse
    3. If mark_as_used=True, update Column C with the service date
    4. If all verses are used, reset all dates and use the first verse

    Returns dict with: book, chapter, verse_start, verse_end, full_text, row_index, total_count
    """
    from io import BytesIO

    try:
        _, resp = dbx.files_download(DANKOFFER_DROPBOX_PATH)
        df = pd.read_excel(BytesIO(resp.content), header=None)

        # Check if first row is a header
        first_cell = str(df.iloc[0, 0]).strip().lower() if pd.notna(df.iloc[0, 0]) else ''
        header_keywords = ['verse', 'bible', 'text', 'reference', 'ref', 'book', 'chapter', 'date', 'gebruikt']
        has_header = any(keyword in first_cell for keyword in header_keywords)

        if has_header:
            # Skip header row
            df = df.iloc[1:].reset_index(drop=True)

        # Read verses and their used dates from Column C (index 2)
        # Column B (index 1) contains the verse text
        verses_data = []
        for idx, row in df.iterrows():
            verse = str(row.iloc[0]).strip() if pd.notna(row.iloc[0]) else ''
            verse_text = str(row.iloc[1]).strip() if len(row) > 1 and pd.notna(row.iloc[1]) else ''
            # Column C (index 2) contains Date Used — may be datetime obj or string
            from datetime import date as _date
            raw_date = row.iloc[2] if len(row) > 2 else None
            date_used_dt = None
            if raw_date is not None and pd.notna(raw_date):
                try:
                    if hasattr(raw_date, 'strftime') and not isinstance(raw_date, str):
                        # pandas/numpy datetime or Python datetime object
                        date_used_dt = pd.Timestamp(raw_date).to_pydatetime().date()
                    else:
                        raw_str = str(raw_date).strip()
                        # Try ISO YYYY-MM-DD first (avoids dayfirst swapping month/day)
                        try:
                            date_used_dt = _date.fromisoformat(raw_str)
                        except ValueError:
                            # Fall back to Dutch / European day-first formats
                            parsed = pd.to_datetime(raw_str, dayfirst=True, errors='coerce')
                            if pd.notna(parsed):
                                date_used_dt = parsed.to_pydatetime().date()
                except Exception:
                    date_used_dt = None

            if verse and verse.lower() not in ('nan', 'none', ''):
                verses_data.append({
                    'verse': verse,
                    'verse_text': verse_text,
                    'date_used_dt': date_used_dt,
                    'row_idx': idx
                })

        if not verses_data:
            return None

        service_date_dt = service_date.date() if hasattr(service_date, 'date') else service_date

        # If the current service date is already assigned to a row, stick to that row
        # (useful when regenerating the same liturgy). Otherwise, select the verse with
        # the oldest non-blank used date and override it. Blank rows are used only when
        # every row is blank; then the first row is used.
        from datetime import date as _date

        existing_for_date = [
            v for v in verses_data if v['date_used_dt'] == service_date_dt
        ]
        if existing_for_date:
            selected = min(existing_for_date, key=lambda v: v['row_idx'])
            already_assigned = True
        else:
            def _sort_key(v):
                # None (blank) dates sort last; otherwise oldest date first; tie by row index
                return (v['date_used_dt'] is None, v['date_used_dt'] or _date.min, v['row_idx'])

            sorted_verses = sorted(verses_data, key=_sort_key)
            selected = sorted_verses[0]
            already_assigned = False

        # If another row already carries the current service date, clear it so we don't
        # end up with duplicate dates after overriding the selected (oldest) row.
        duplicate_row_indices = [
            v['row_idx'] for v in verses_data
            if v['row_idx'] != selected['row_idx'] and v['date_used_dt'] == service_date_dt
        ]

        verse_text = selected['verse']

        # Parse verse text like "Psalmen 50:14-15" or "Psalmen 50:14" or "Deuteronomium 16:16b-17"
        import re
        match = re.match(r'^(.+?)\s+(\d+):(\d+[a-z]?)(?:-(\d+))?$', verse_text.strip())
        if not match:
            return None

        book = match.group(1).strip()
        chapter = int(match.group(2))
        verse_start_str = match.group(3).rstrip('abcdefghijklmnopqrstuvwxyz')
        verse_start = int(verse_start_str)
        verse_end = int(match.group(4)) if match.group(4) else None

        # Count still-unassigned verses (for display purposes)
        unused_count = len([v for v in verses_data if v['date_used_dt'] is None])

        result = {
            'book': book,
            'chapter': chapter,
            'verse_start': verse_start,
            'verse_end': verse_end,
            'full_text': verse_text,
            'verse_text': selected.get('verse_text', ''),  # Verse text from Excel column B
            'row_index': selected['row_idx'] + 1,  # 1-indexed for user display
            'total_count': len(verses_data),
            'unused_count': unused_count,
            'reset_needed': False,
            'already_assigned': already_assigned,
            'date_assigned': selected['date_used_dt'].isoformat() if selected['date_used_dt'] else None
        }

        # Update the Dankoffer.xlsx to mark this verse as used (override oldest date)
        if mark_as_used:
            try:
                _mark_dankoffer_verse_as_used(
                    dbx, selected['row_idx'], service_date,
                    reset_all=False, clear_row_indices=duplicate_row_indices
                )
                result['marked_as_used'] = True
                result['mark_error'] = None
            except Exception as e:
                error_msg = str(e)
                print(f'[Dankoffer] Warning: Could not mark verse as used: {e}')
                result['marked_as_used'] = False
                result['mark_error'] = error_msg

        return result

    except Exception as e:
        print(f'[Dankoffer] Error reading dankoffer file: {e}')
        import traceback
        traceback.print_exc()
        return None


def _debug_dankoffer_verse(dbx, service_date: datetime) -> dict:
    """Return parsed Dankoffer.xlsx rows and which would be selected, without marking."""
    from io import BytesIO
    from datetime import date as _date

    _, resp = dbx.files_download(DANKOFFER_DROPBOX_PATH)
    df = pd.read_excel(BytesIO(resp.content), header=None)

    first_cell = str(df.iloc[0, 0]).strip().lower() if pd.notna(df.iloc[0, 0]) else ''
    header_keywords = ['verse', 'bible', 'text', 'reference', 'ref', 'book', 'chapter', 'date', 'gebruikt']
    has_header = any(keyword in first_cell for keyword in header_keywords)
    if has_header:
        df = df.iloc[1:].reset_index(drop=True)

    verses_data = []
    for idx, row in df.iterrows():
        verse = str(row.iloc[0]).strip() if pd.notna(row.iloc[0]) else ''
        verse_text = str(row.iloc[1]).strip() if len(row) > 1 and pd.notna(row.iloc[1]) else ''
        raw_date = row.iloc[2] if len(row) > 2 else None
        date_used_dt = None
        date_used_raw = str(raw_date).strip() if raw_date is not None and pd.notna(raw_date) else ''
        if raw_date is not None and pd.notna(raw_date):
            try:
                if hasattr(raw_date, 'strftime') and not isinstance(raw_date, str):
                    date_used_dt = pd.Timestamp(raw_date).to_pydatetime().date()
                else:
                    from datetime import date as _date
                    raw_str = str(raw_date).strip()
                    # Try ISO YYYY-MM-DD first (avoids dayfirst swapping month/day)
                    try:
                        date_used_dt = _date.fromisoformat(raw_str)
                    except ValueError:
                        parsed = pd.to_datetime(raw_str, dayfirst=True, errors='coerce')
                        if pd.notna(parsed):
                            date_used_dt = parsed.to_pydatetime().date()
            except Exception:
                date_used_dt = None

        if verse and verse.lower() not in ('nan', 'none', ''):
            verses_data.append({
                'verse': verse,
                'verse_text': verse_text,
                'date_used_dt': date_used_dt,
                'date_used_raw': date_used_raw,
                'row_idx': idx
            })

    service_date_dt = service_date.date() if hasattr(service_date, 'date') else service_date

    def _sort_key(v):
        return (v['date_used_dt'] is None, v['date_used_dt'] or _date.min, v['row_idx'])

    sorted_verses = sorted(verses_data, key=_sort_key)
    selected = sorted_verses[0] if sorted_verses else None

    rows = []
    for v in verses_data:
        rows.append({
            'row_idx': v['row_idx'],
            'verse': v['verse'],
            'verse_text_preview': v['verse_text'][:60] if v['verse_text'] else '',
            'date_used_raw': v['date_used_raw'],
            'date_used_parsed': v['date_used_dt'].isoformat() if v['date_used_dt'] else None,
            'selected': v is selected
        })

    return {
        'service_date': service_date_dt.isoformat(),
        'selected_row_idx': selected['row_idx'] if selected else None,
        'selected_verse': selected['verse'] if selected else None,
        'rows': rows,
        'has_header': has_header
    }


def _mark_dankoffer_verse_as_used(dbx, row_idx: int, service_date: datetime,
                                   reset_all: bool = False, clear_row_indices: list = None):
    """
    Update Dankoffer.xlsx in Dropbox to mark a verse as used (Column C).
    Updates just the selected row with the new date, and optionally clears
    stale dates from other rows (e.g. when overriding an existing assignment).
    Auto-detects if there's a header row based on first cell content.
    """
    try:
        from io import BytesIO
        import openpyxl

        # Download current file
        _, resp = dbx.files_download(DANKOFFER_DROPBOX_PATH)
        wb = openpyxl.load_workbook(BytesIO(resp.content))
        ws = wb.active

        # Detect if row 1 is a header by checking if A1 looks like a header
        first_cell = str(ws.cell(row=1, column=1).value).strip().lower() if ws.cell(row=1, column=1).value else ''
        # If A1 contains words like "verse", "bible", "text", "reference", it's likely a header
        header_keywords = ['verse', 'bible', 'text', 'reference', 'ref', 'book', 'chapter', 'date', 'gebruikt']
        has_header = any(keyword in first_cell for keyword in header_keywords)

        # Calculate Excel row: if header exists, data starts at row 2
        if has_header:
            excel_row = row_idx + 2  # row_idx 0 -> Excel row 2 (first data row after header)
            print(f'[Dankoffer] Header detected. Writing to row {excel_row} (row_idx={row_idx})')
        else:
            excel_row = row_idx + 1  # row_idx 0 -> Excel row 1
            print(f'[Dankoffer] No header detected. Writing to row {excel_row} (row_idx={row_idx})')

        date_str = service_date.strftime('%Y-%m-%d')

        # Clear stale service-date assignments from other rows when requested
        if clear_row_indices:
            for ci in clear_row_indices:
                clear_excel_row = ci + 2 if has_header else ci + 1
                ws.cell(row=clear_excel_row, column=3).value = None
                print(f'[Dankoffer] Cleared stale date at row {clear_excel_row}, col 3')

        # Read current value for logging
        current_val = ws.cell(row=excel_row, column=3).value
        print(f'[Dankoffer] Current value in row {excel_row}, col 3: {current_val}')

        # Update the selected row's date
        ws.cell(row=excel_row, column=3).value = date_str
        print(f'[Dankoffer] Setting row {excel_row}, col 3 to: {date_str}')

        # Save to BytesIO
        output = BytesIO()
        wb.save(output)
        output.seek(0)

        # Upload back to Dropbox
        dbx.files_upload(output.getvalue(), DANKOFFER_DROPBOX_PATH, mode=dropbox.files.WriteMode.overwrite)
        print(f'[Dankoffer] Successfully marked verse at row {excel_row}, column C as used on {date_str}')

    except Exception as e:
        print(f'[Dankoffer] Error updating dankoffer file: {e}')
        import traceback
        traceback.print_exc()
        raise


def _preview_dankoffer_verse(dbx, service_date: datetime) -> Optional[Dict]:
    """Preview which verse will be used without marking it as used."""
    return _get_dankoffer_verse(dbx, service_date, mark_as_used=False)


def _parse_verse_reference(verse_text: str) -> Optional[Dict]:
    """Parse a verse reference like 'Psalmen 50:14-15' or 'Psalmen 50:14'."""
    import re
    match = re.match(r'^(.+?)\s+(\d+):(\d+)(?:-(\d+))?$', verse_text.strip())
    if not match:
        return None

    return {
        'book': match.group(1).strip(),
        'chapter': match.group(2),
        'verse_start': match.group(3),
        'verse_end': match.group(4),  # None if single verse
    }


@app.route('/liturgie/fill-data', methods=['POST'])
def liturgie_fill_data():
    """
    Auto-populate Main Liturgy file.xlsx with:
    - People on duty from Takenrooster (B4-B12)
    - Dankoffer verse from Dankoffer.xlsx (B21-E21)
    - Tikkie link from email (if available)

    Uses openpyxl to preserve formatting, images, and other content.
    Only modifies specific cells without changing the rest of the file.

    Returns a new Excel file with populated data and alert info.
    """
    excel_file = request.files.get('excel_file')
    if not excel_file or not excel_file.filename:
        return jsonify({'error': 'Excel bestand is verplicht.'}), 400

    excel_bytes = excel_file.read()

    try:
        # Use openpyxl to preserve formatting and images
        from io import BytesIO
        import openpyxl

        # Load workbook preserving all features including data validation
        wb = openpyxl.load_workbook(BytesIO(excel_bytes), data_only=False, keep_links=True)
        ws = wb['Data'] if 'Data' in wb.sheetnames else wb.active

        # Get date from B3 (row 3, column 2 in openpyxl 1-indexed)
        date_cell = ws.cell(row=3, column=2)
        date_val = date_cell.value

        if not date_val:
            return jsonify({'error': 'Geen datum gevonden in cel B3.'}), 400

        # Parse the date
        if isinstance(date_val, datetime):
            service_date = date_val
        else:
            try:
                service_date = datetime.strptime(str(date_val), '%d-%m-%Y') if '-' in str(date_val) else datetime.strptime(str(date_val), '%Y-%m-%d')
            except ValueError:
                try:
                    service_date = pd.to_datetime(str(date_val), dayfirst=True).to_pydatetime()
                except Exception:
                    return jsonify({'error': f'Ongeldige datum in cel B3: {date_val}'}), 400

        # Get takenrooster entry for this date
        taken = _get_takenrooster()
        entry = None
        for e in taken.get('entries', []):
            entry_date = e['date']
            if hasattr(entry_date, 'date'):
                entry_date = entry_date.date()
            else:
                entry_date = entry_date
            if entry_date == service_date.date():
                entry = e
                break

        if not entry:
            return jsonify({
                'error': f'Geen dienst gevonden in takenrooster voor {service_date.strftime("%d-%m-%Y")}'
            }), 404

        # Track what was already filled vs what we populated
        alerts = {
            'already_filled': [],
            'auto_populated': [],
            'not_found': []
        }

        # Helper function to get cell value as string
        def get_cell_value(row, col):
            val = ws.cell(row=row, column=col).value
            return str(val).strip() if val else ''

        # Helper function to set cell value while preserving formatting
        def set_cell_value(row, col, value, field_name):
            cell = ws.cell(row=row, column=col)
            current_val = str(cell.value).strip() if cell.value else ''

            if current_val and current_val.lower() not in ('nan', 'none', ''):
                alerts['already_filled'].append(f'{field_name}: {current_val}')
                return False
            elif value:
                cell.value = value
                alerts['auto_populated'].append(f'{field_name}: {value}')
                return True
            return False

        # Define the fields to populate (legacy excel row, field name, takenrooster key, excel column)
        # Rows are resolved by their column-A label because templates may insert rows.
        field_mapping = [
            (4, 'Voorganger', 'predikant', 2),      # B4
            (5, 'OvD', 'ovd', 2),                   # B5
            (6, '1e Ontvangst', '1eo', 2),          # B6
            (7, 'Muzikanten', 'muziek', 2),         # B7
            (8, 'Voorzangers', 'voorzangers', 2),   # B8
            (9, 'Beamer', 'beamer', 2),             # B9
            (10, 'Geluid', 'multimedia', 2),        # B10
            (11, 'KND', 'knd', 2),                  # B11
            (12, 'Tieners', 'tieners', 2),          # B12
        ]

        # Populate the duty fields next to their labels
        for legacy_row, field_name, taken_key, col in field_mapping:
            row = _duty_row(ws, field_name, legacy_row)
            new_val = str(entry.get(taken_key, '')).strip()
            if not new_val:
                alerts['not_found'].append(f'{field_name}: niet gevonden in takenrooster')
            elif new_val:
                if set_cell_value(row, col, new_val, field_name):
                    _clear_orphan_value(ws, row, legacy_row, col)

        # Get dankoffer verse from Dropbox
        dbx = _get_dbx_liturgie()
        dankoffer = _get_dankoffer_verse(dbx, service_date)

        # Dankoffer row (located by label; the template may insert rows)
        dankoffer_row = _find_dankoffer_row(ws)
        print(f'[Liturgie Fill] Dankoffer data: {dankoffer}')

        if dankoffer:
            # Read Boeken sheet for validation (search all columns)
            valid_books = []
            if 'Boeken' in wb.sheetnames:
                boeken_ws = wb['Boeken']
                for row in range(1, boeken_ws.max_row + 1):
                    # Check all columns (1-3) for book names
                    for col in range(1, 4):
                        book_name = boeken_ws.cell(row=row, column=col).value
                        if book_name and isinstance(book_name, str):
                            book_str = book_name.strip()
                            if book_str and len(book_str) > 1:
                                valid_books.append(book_str)
                # Remove duplicates while preserving order
                seen = set()
                unique_books = []
                for book in valid_books:
                    book_lower = book.lower()
                    if book_lower not in seen:
                        seen.add(book_lower)
                        unique_books.append(book)
                valid_books = unique_books
                print(f'[Liturgie Fill] Found {len(valid_books)} valid books in Boeken sheet (all columns)')
                print(f'[Liturgie Fill] First 15 books: {valid_books[:15]}')

            # Validate dankoffer book name against Boeken list
            dankoffer_book = dankoffer['book']
            book_valid = False
            if valid_books:
                # Check exact match or partial match (case-insensitive)
                dankoffer_book_normalized = dankoffer_book.lower().replace(' ', '').replace('.', '').replace('ii', '2')
                print(f'[Liturgie Fill] Looking for book: "{dankoffer_book}" (normalized: "{dankoffer_book_normalized}")')

                for valid_book in valid_books:
                    valid_book_normalized = valid_book.lower().replace(' ', '').replace('.', '').replace('ii', '2')

                    # Check various match types
                    exact_match = dankoffer_book.lower() == valid_book.lower()
                    contains_match = dankoffer_book.lower() in valid_book.lower() or valid_book.lower() in dankoffer_book.lower()
                    normalized_match = dankoffer_book_normalized == valid_book_normalized

                    if exact_match or contains_match or normalized_match:
                        book_valid = True
                        # Use the exact name from Boeken list for consistency
                        dankoffer_book = valid_book
                        print(f'[Liturgie Fill] ✓ Validated book name: "{dankoffer_book}" (match type: exact={exact_match}, contains={contains_match}, normalized={normalized_match})')
                        break

                if not book_valid:
                    alerts['already_filled'].append(f'⚠️ Dankoffer boek "{dankoffer["book"]}" NIET gevonden in Boeken lijst! Controleer spelling.')
                    print(f'[Liturgie Fill] WARNING: Book "{dankoffer["book"]}" not found in {len(valid_books)} books')
                    print(f'[Liturgie Fill] Boeken list sample: {valid_books[40:50] if len(valid_books) > 50 else valid_books}')

            # Check current values in dankoffer cells
            current_b21 = get_cell_value(dankoffer_row, 2)
            current_c21 = get_cell_value(dankoffer_row, 3)
            current_d21 = get_cell_value(dankoffer_row, 4)
            current_e21 = get_cell_value(dankoffer_row, 5)
            print(f'[Liturgie Fill] Current dankoffer values - B21: "{current_b21}", C21: "{current_c21}", D21: "{current_d21}", E21: "{current_e21}"')

            # Set all dankoffer cells (directly, without individual alerts)
            dankoffer_filled_parts = []
            
            # Helper to set cell without adding to alerts; force=True overwrites existing data
            def set_dankoffer_cell(row, col, value, force=False):
                cell = ws.cell(row=row, column=col)
                current_val = str(cell.value).strip() if cell.value else ''
                if not force and current_val and current_val.lower() not in ('nan', 'none', ''):
                    return False  # Already has content
                elif value is not None and value != '':
                    cell.value = value  # int values written directly as numbers
                    return True
                return False
            
            # B21: Book name (only if validation passed or no Boeken sheet)
            if book_valid or not valid_books:
                result_b21 = set_dankoffer_cell(dankoffer_row, 2, dankoffer_book, force=True)
                print(f'[Liturgie Fill] B21 set result: {result_b21}, value: {dankoffer_book}')
                if result_b21:
                    dankoffer_filled_parts.append(dankoffer_book)
            else:
                result_b21 = False
                print(f'[Liturgie Fill] B21 NOT set - book validation failed')

            # C21: Chapter (H.S. / pasal)
            result_c21 = set_dankoffer_cell(dankoffer_row, 3, dankoffer['chapter'], force=True)
            print(f'[Liturgie Fill] C21 set result: {result_c21}, value: {dankoffer["chapter"]}')
            if result_c21:
                dankoffer_filled_parts.append(dankoffer['chapter'])

            # D21: Start verse (ayat)
            result_d21 = set_dankoffer_cell(dankoffer_row, 4, dankoffer['verse_start'], force=True)
            print(f'[Liturgie Fill] D21 set result: {result_d21}, value: {dankoffer["verse_start"]}')
            if result_d21:
                verse_text = dankoffer['verse_start']
                if dankoffer['verse_end']:
                    verse_text += f'-{dankoffer["verse_end"]}'
                dankoffer_filled_parts.append(verse_text)

            # E21: End verse (ayat) - only if there's an end verse
            if dankoffer['verse_end']:
                result_e21 = set_dankoffer_cell(dankoffer_row, 5, dankoffer['verse_end'], force=True)
                print(f'[Liturgie Fill] E21 set result: {result_e21}, value: {dankoffer["verse_end"]}')

            # Tekst column: write the verse text from Dankoffer.xlsx so liturgi_core.py
            # uses it instead of falling back to the Bible JSON.
            header_row = _find_readings_header_row(ws, dankoffer_row)
            tekst_col = None
            for col in range(2, 13):
                header_val = str(ws.cell(row=header_row, column=col).value or '').strip().lower()
                if header_val in ('tekst', 'text'):
                    tekst_col = col
                    break
            if not tekst_col:
                # Create a Tekst header in the first empty cell from column I onward
                for col in range(9, 13):
                    if not ws.cell(row=header_row, column=col).value:
                        ws.cell(row=header_row, column=col).value = 'Tekst'
                        tekst_col = col
                        break
            if tekst_col:
                ws.cell(row=dankoffer_row, column=tekst_col).value = dankoffer.get('verse_text', '')
                print(f'[Liturgie Fill] Tekst column {tekst_col} set to verse text for row {dankoffer_row}')

            # Add simplified one-line dankoffer alert
            if dankoffer_filled_parts:
                alerts['auto_populated'].append(f'Dankoffer vers: {dankoffer["full_text"]}')

            # Store results for response
            dankoffer_cells = {
                'B21_filled': result_b21,
                'C21_filled': result_c21,
                'D21_filled': result_d21,
                'E21_filled': result_e21 if dankoffer['verse_end'] else False,
                'B21_value': dankoffer['book'],
                'C21_value': dankoffer['chapter'],
                'D21_value': dankoffer['verse_start'],
                'E21_value': dankoffer['verse_end'] if dankoffer['verse_end'] else None
            }
        else:
            print(f'[Liturgie Fill] No dankoffer data returned!')
            dankoffer_cells = None

        # Try to get Tikkie link from email if available
        tikkie_found = False
        try:
            reader = OutlookCollecteReader()
            if reader.is_authenticated():
                email_data = reader.fetch_collecte_data(target_date=service_date, since_days=60)
                tikkie_url = email_data.get('dankoffer_url', '')
                if tikkie_url:
                    tikkie_found = True
                    # Find Tikkie link row by looking for "Tikkie link" label in column A
                    tikkie_row = None
                    for row in range(1, ws.max_row + 1):
                        label = str(ws.cell(row=row, column=1).value).strip().lower() if ws.cell(row=row, column=1).value else ''
                        if 'tikkie' in label or 'qr_link' in label:
                            tikkie_row = row
                            break

                    if tikkie_row is not None:
                        set_cell_value(tikkie_row, 2, tikkie_url, 'Tikkie link')
                else:
                    alerts['not_found'].append('Tikkie link niet gevonden in e-mail')
            else:
                alerts['not_found'].append('Outlook niet geauthenticeerd - Tikkie link niet opgehaald')
        except Exception as e:
            print(f'[Liturgie Fill] Could not fetch Tikkie link: {e}')
            alerts['not_found'].append(f'Tikkie link ophalen mislukt: {str(e)}')

        # Save the modified Excel preserving all formatting
        output = BytesIO()
        wb.save(output)
        output.seek(0)

        # Encode for response
        excel_b64 = base64.b64encode(output.read()).decode('ascii')

        # Prepare dankoffer info for response
        dankoffer_info = None
        if dankoffer:
            # Build status detail message for blue box
            status_parts = []
            if dankoffer.get('already_assigned'):
                status_parts.append('Dit vers was al toegewezen aan deze datum')
            elif dankoffer.get('marked_as_used'):
                status_parts.append('Nieuwe toewijzing toegevoegd aan Dankoffer.xlsx')
            
            if dankoffer.get('reset_needed'):
                status_parts.append('Alle verzen waren gebruikt → oudste verzen worden hergebruikt')
            
            status_parts.append(f'Rij {dankoffer["row_index"]} van {dankoffer["total_count"]} ({dankoffer["unused_count"]} resterend)')
            
            dankoffer_info = {
                'verse': dankoffer['full_text'],
                'row_index': dankoffer['row_index'],
                'total_count': dankoffer['total_count'],
                'unused_count': dankoffer['unused_count'],
                'reset_needed': dankoffer.get('reset_needed', False),
                'marked_as_used': dankoffer.get('marked_as_used', False),
                'already_assigned': dankoffer.get('already_assigned', False),
                'date_assigned': dankoffer.get('date_assigned'),
                'mark_error': dankoffer.get('mark_error'),
                'status_detail': ' • '.join(status_parts),
                'cells': dankoffer_cells
            }

        filename = f'Main Liturgy file {service_date.strftime("%Y%m%d")}.xlsx'
        return jsonify({
            'excel_data': excel_b64,
            'filename': filename,
            'alerts': alerts,
            'service_date': service_date.strftime('%d-%m-%Y'),
            'dankoffer_verse': dankoffer['full_text'] if dankoffer else None,
            'dankoffer_info': dankoffer_info
        })

    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({'error': str(e)}), 500


# ---------------------------------------------------------------------------
# Dankoffer Preview Endpoint
# ---------------------------------------------------------------------------

@app.route('/liturgie/preview-dankoffer', methods=['POST'])
def preview_dankoffer():
    """
    Preview which dankoffer verse will be used for a given date.
    Does NOT mark the verse as used - just shows what would be selected.

    Request body: { "date": "2026-05-11" } (ISO format)
    """
    data = request.get_json(force=True)
    date_str = data.get('date', '')

    if not date_str:
        return jsonify({'error': 'Geen datum opgegeven.'}), 400

    try:
        service_date = datetime.strptime(date_str, '%Y-%m-%d')
    except ValueError:
        return jsonify({'error': 'Ongeldige datum formaat. Gebruik YYYY-MM-DD.'}), 400

    try:
        dbx = _get_dbx_liturgie()
        dankoffer = _preview_dankoffer_verse(dbx, service_date)

        if not dankoffer:
            return jsonify({
                'error': 'Geen dankoffer verzen gevonden in Dankoffer.xlsx.'
            }), 404

        return jsonify({
            'verse': dankoffer['full_text'],
            'row_index': dankoffer['row_index'],
            'total_count': dankoffer['total_count'],
            'unused_count': dankoffer['unused_count'],
            'reset_needed': dankoffer.get('reset_needed', False),
            'service_date': service_date.strftime('%d-%m-%Y'),
            'message': f'Vers {dankoffer["row_index"]} van {dankoffer["total_count"]} zal gebruikt worden.' +
                       (' (ALLE verzen zijn al gebruikt - cyclus wordt gereset!)' if dankoffer.get('reset_needed') else '')
        })

    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({'error': str(e)}), 500


@app.route('/liturgie/debug-dankoffer', methods=['GET'])
def debug_dankoffer():
    """Debug endpoint to inspect Dankoffer.xlsx rows and selection for a date."""
    from datetime import datetime as _datetime
    date_str = request.args.get('date', '')
    if not date_str:
        return jsonify({'error': 'Geen datum opgegeven. Gebruik ?date=YYYY-MM-DD'}), 400
    try:
        service_date = _datetime.strptime(date_str, '%Y-%m-%d')
    except ValueError:
        return jsonify({'error': 'Ongeldige datum formaat. Gebruik YYYY-MM-DD.'}), 400
    try:
        dbx = _get_dbx_liturgie()
        result = _debug_dankoffer_verse(dbx, service_date)
        return jsonify(result)
    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({'error': str(e)}), 500


# ---------------------------------------------------------------------------
# Liturgie Auto-Fill Preview Endpoint
# ---------------------------------------------------------------------------

@app.route('/liturgie/preview-fill-data', methods=['POST'])
def preview_liturgie_fill_data():
    """
    Preview what changes would be made to Main Liturgy file.xlsx
    Reads from working folder and returns preview without saving.
    """
    try:
        # Read Excel from working folder
        working_file_path = '/working/folder/file mingguan/Main Liturgy file.xlsx'
        
        # For now, since we can't access the working folder directly in this context,
        # we'll need the user to upload the file first, then we'll cache it
        # In production, this would read directly from the working folder
        
        if 'excel_data' not in request.files:
            return jsonify({'error': 'Geen Excel bestand geüpload. Upload eerst Main Liturgy file.xlsx'}), 400
            
        excel_file = request.files['excel_data']
        excel_bytes = excel_file.read()
        
        # Load with openpyxl to preserve formatting
        from openpyxl import load_workbook
        from io import BytesIO
        
        wb = load_workbook(BytesIO(excel_bytes))
        ws = wb['Data'] if 'Data' in wb.sheetnames else wb.active
        
        # Get service date from Data sheet B3
        service_date_raw = ws.cell(row=3, column=2).value
        if not service_date_raw:
            return jsonify({'error': 'Geen datum gevonden in cel B3 (Data tab)'}), 400
            
        # Parse date
        if isinstance(service_date_raw, str):
            try:
                service_date = datetime.strptime(service_date_raw, '%d-%m-%Y')
            except ValueError:
                try:
                    service_date = datetime.strptime(service_date_raw, '%Y-%m-%d')
                except ValueError:
                    return jsonify({'error': f'Ongeldige datum formaat in B3: {service_date_raw}'}), 400
        else:
            service_date = service_date_raw
            
        # Preview data - get from sources without saving
        preview = {
            'service_date': service_date.strftime('%d-%m-%Y'),
            'current_values': {},
            'proposed_changes': {},
            'alerts': {
                'not_found': [],
                'warnings': []
            }
        }
        
        # Get current values from Excel — rows resolved by column-A label
        field_mapping = [
            (4, 'Voorganger'),       # B4
            (5, 'OvD'),              # B5
            (6, '1e Ontvangst'),     # B6
            (7, 'Muzikanten'),       # B7
            (8, 'Voorzangers'),      # B8
            (9, 'Beamer'),           # B9
            (10, 'Geluid'),          # B10
            (11, 'KND'),             # B11
            (12, 'Tieners'),         # B12
        ]
        
        for legacy_row, field_name in field_mapping:
            row = _duty_row(ws, field_name, legacy_row)
            current_val = str(ws.cell(row=row, column=2).value).strip() if ws.cell(row=row, column=2).value else ''
            preview['current_values'][field_name] = current_val
            
        # Current Tikkie link
        tikkie_row = None
        for row in range(1, ws.max_row + 1):
            label = str(ws.cell(row=row, column=1).value).strip().lower() if ws.cell(row=row, column=1).value else ''
            if 'tikkie' in label or 'qr_link' in label:
                tikkie_row = row
                break
        if tikkie_row:
            current_tikkie = str(ws.cell(row=tikkie_row, column=2).value).strip() if ws.cell(row=tikkie_row, column=2).value else ''
            preview['current_values']['Tikkie link'] = current_tikkie
            
        # Current Dankoffer verse (book | chapter | verse_start | verse_end on the Dankoffer row)
        dankoffer_row = _find_dankoffer_row(ws)
        dankoffer_book = str(ws.cell(row=dankoffer_row, column=2).value).strip() if ws.cell(row=dankoffer_row, column=2).value else ''
        dankoffer_chapter = str(ws.cell(row=dankoffer_row, column=3).value).strip() if ws.cell(row=dankoffer_row, column=3).value else ''
        dankoffer_verse = str(ws.cell(row=dankoffer_row, column=4).value).strip() if ws.cell(row=dankoffer_row, column=4).value else ''
        dankoffer_verse_end = str(ws.cell(row=dankoffer_row, column=5).value).strip() if ws.cell(row=dankoffer_row, column=5).value else ''
        if dankoffer_book and dankoffer_chapter and dankoffer_verse:
            current_verse = f'{dankoffer_book} {dankoffer_chapter}:{dankoffer_verse}'
            if dankoffer_verse_end:
                current_verse += f'-{dankoffer_verse_end}'
            preview['current_values']['Dankoffer vers'] = current_verse
        else:
            preview['current_values']['Dankoffer vers'] = ''
        
        # Get proposed values from sources
        try:
            takenrooster_data = _get_takenrooster()
            takenrooster = takenrooster_data.get('entries', [])
            entry = None
            for tr_entry in takenrooster:
                entry_date = tr_entry.get('date')
                if entry_date and entry_date.date() == service_date.date():
                    entry = tr_entry
                    break
            
            if entry:
                taken_mapping = {
                    'Voorganger': 'predikant',
                    'OvD': 'ovd',
                    '1e Ontvangst': '1eo',
                    'Muzikanten': 'muziek',
                    'Voorzangers': 'voorzangers',
                    'Beamer': 'beamer',
                    'Geluid': 'multimedia',
                    'KND': 'knd',
                    'Tieners': 'tieners',
                }
                
                for field_name, key in taken_mapping.items():
                    new_val = str(entry.get(key, '')).strip()
                    if new_val:
                        preview['proposed_changes'][field_name] = new_val
            else:
                preview['alerts']['not_found'].append(f'Geen dienst gevonden in takenrooster voor {service_date.strftime("%d-%m-%Y")}')
        except Exception as e:
            preview['alerts']['warnings'].append(f'Fout bij ophalen takenrooster: {str(e)}')
        
        # Get Tikkie link
        try:
            reader = OutlookCollecteReader()
            if reader.is_authenticated():
                email_data = reader.fetch_collecte_data(target_date=service_date, since_days=60)
                tikkie_url = email_data.get('dankoffer_url', '')
                if tikkie_url:
                    preview['proposed_changes']['Tikkie link'] = tikkie_url
                else:
                    preview['alerts']['not_found'].append('Tikkie link niet gevonden in e-mail')
            else:
                preview['alerts']['warnings'].append('Outlook niet geauthenticeerd - Tikkie link niet opgehaald')
        except Exception as e:
            preview['alerts']['warnings'].append(f'Fout bij ophalen Tikkie: {str(e)}')
        
        # Get Dankoffer verse
        try:
            dbx = _get_dbx_liturgie()
            dankoffer = _get_dankoffer_verse(dbx, service_date, mark_as_used=False)  # Preview only, don't mark
            
            if dankoffer:
                verse_text = f"{dankoffer['book']} {dankoffer['chapter']}:{dankoffer['verse_start']}"
                if dankoffer['verse_end']:
                    verse_text += f"-{dankoffer['verse_end']}"
                preview['proposed_changes']['Dankoffer vers'] = verse_text
                preview['dankoffer_info'] = {
                    'verse': verse_text,
                    'row_index': dankoffer['row_index'],
                    'total_count': dankoffer['total_count'],
                    'already_assigned': dankoffer.get('already_assigned', False)
                }
            else:
                preview['alerts']['not_found'].append('Geen Dankoffer verzen gevonden')
        except Exception as e:
            preview['alerts']['warnings'].append(f'Fout bij ophalen Dankoffer: {str(e)}')
        
        return jsonify(preview)

    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({'error': str(e)}), 500

    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({'error': str(e)}), 500


# ---------------------------------------------------------------------------
# Liturgie Auto-Fill Working File Endpoint (Dropbox Direct)
# ---------------------------------------------------------------------------

@app.route('/liturgie/auto-fill-working-file', methods=['POST'])
def auto_fill_working_file():
    """Auto-fill the Main Liturgy file from Dropbox working folder"""
    from io import BytesIO
    from openpyxl import load_workbook
    
    try:
        # Get selected changes from request
        data = request.get_json() or {}
        selected_changes = data.get('selected_changes', [])
        print(f"[AutoFill] Selected changes: {selected_changes}")
        
        # Get Dropbox client
        dbx = _get_dbx_liturgie()
        if not dbx:
            return jsonify({'error': 'Dropbox niet geconfigureerd'}), 500
        
        # Read Main Liturgy file from Dropbox (latest dated version or fallback)
        data = request.get_json() or {}
        main_file_path = _resolve_main_liturgy_path(dbx, data.get('main_file'))
        try:
            resp = dbx.files_download(main_file_path)
            file_bytes = resp[1].content
        except Exception as e:
            return jsonify({'error': f'Kon Main Liturgy file niet laden van Dropbox: {str(e)}'}), 500
        
        # Load Excel
        wb = load_workbook(BytesIO(file_bytes))
        ws_data = wb['Data']
        ws_active = wb.active
        
        # Get service date from Data sheet
        service_date_raw = ws_data['B3'].value
        print(f"[Working File AutoFill] Data!B3 value: {service_date_raw}")
        
        # Parse date
        if isinstance(service_date_raw, str):
            try:
                service_date = datetime.strptime(service_date_raw, '%d-%m-%Y')
            except ValueError:
                try:
                    service_date = datetime.strptime(service_date_raw, '%Y-%m-%d')
                except ValueError:
                    return jsonify({'error': f'Ongeldige datum formaat in D4: {service_date_raw}'}), 400
        else:
            service_date = service_date_raw
        
        # Track what was filled
        alerts = {
            'already_filled': [],
            'auto_populated': [],
            'not_found': []
        }
        
        # Helper to set cell value
        def set_cell_value(ws, row, col, value, field_name, force=False):
            cell = ws.cell(row=row, column=col)
            current_val = str(cell.value).strip() if cell.value else ''
            
            if current_val and current_val.lower() not in ('nan', 'none', ''):
                if force:
                    # Force update - overwrite existing value
                    cell.value = value
                    alerts['auto_populated'].append(f'{field_name}: {value} (overschreven)')
                    return True
                else:
                    alerts['already_filled'].append(f'{field_name}: {current_val}')
                    return False
            elif value:
                cell.value = value
                alerts['auto_populated'].append(f'{field_name}: {value}')
                return True
            return False
        
        # 1. Populate B4-B12 from Takenrooster
        print(f"[AutoFill] Getting takenrooster for date: {service_date}")
        takenrooster_data = _get_takenrooster()
        takenrooster = takenrooster_data.get('entries', [])
        print(f"[AutoFill] Found {len(takenrooster)} takenrooster entries")
        entry = None
        for tr_entry in takenrooster:
            entry_date = tr_entry.get('date')
            if entry_date and entry_date.date() == service_date.date():
                entry = tr_entry
                break
        
        if entry:
            print(f"[AutoFill] Found entry: {entry}")
            field_mapping = [
                (4, 'Voorganger', 'predikant'),
                (5, 'OvD', 'ovd'),
                (6, '1e Ontvangst', '1eo'),
                (7, 'Muzikanten', 'muziek'),
                (8, 'Voorzangers', 'voorzangers'),
                (9, 'Beamer', 'beamer'),
                (10, 'Geluid', 'multimedia'),
                (11, 'KND', 'knd'),
                (12, 'Tieners', 'tieners'),
            ]
            
            for legacy_row, field_name, taken_key in field_mapping:
                row = _duty_row(ws_active, field_name, legacy_row)
                new_val = str(entry.get(taken_key, '')).strip()
                print(f"[AutoFill] {field_name} ({taken_key}): '{new_val}' -> row {row}")
                # Force update if field is in selected_changes
                force_update = field_name in selected_changes
                if new_val:
                    result = set_cell_value(ws_active, row, 2, new_val, field_name, force=force_update)
                    if result:
                        _clear_orphan_value(ws_active, row, legacy_row, 2)
                    print(f"[AutoFill]   -> set_cell_value result: {result} (force={force_update})")
                else:
                    alerts['not_found'].append(f'{field_name}: niet gevonden in takenrooster')
        else:
            print(f"[AutoFill] No entry found for date {service_date}")
            alerts['not_found'].append(f'Geen dienst gevonden in takenrooster voor {service_date.strftime("%d-%m-%Y")}')
        
        # 2. Populate Tikkie link
        try:
            reader = OutlookCollecteReader()
            if reader.is_authenticated():
                email_data = reader.fetch_collecte_data(target_date=service_date, since_days=60)
                tikkie_url = email_data.get('dankoffer_url', '')
                if tikkie_url:
                    tikkie_row = None
                    for row in range(1, ws_active.max_row + 1):
                        label = str(ws_active.cell(row=row, column=1).value).strip().lower() if ws_active.cell(row=row, column=1).value else ''
                        if 'tikkie' in label or 'qr_link' in label:
                            tikkie_row = row
                            break
                    if tikkie_row:
                        set_cell_value(ws_active, tikkie_row, 2, tikkie_url, 'Tikkie link')
                else:
                    alerts['not_found'].append('Tikkie link niet gevonden in e-mail')
            else:
                alerts['not_found'].append('Outlook niet geauthenticeerd - Tikkie link niet opgehaald')
        except Exception as e:
            alerts['not_found'].append(f'Tikkie link ophalen mislukt: {str(e)}')
        
        # 3. Populate Dankoffer verse
        dankoffer = _get_dankoffer_verse(dbx, service_date, mark_as_used=True)
        dankoffer_info = None

        if dankoffer:
            dankoffer_row = _find_dankoffer_row(ws_active)
            header_row = _find_readings_header_row(ws_active, dankoffer_row)

            # Helpers to treat placeholder/empty markers as blank
            _empty_markers = {'nan', 'none', '', '(leeg)', 'leeg', '(empty)', 'empty', 'nvt', '-', '—', '...'}

            def _is_empty_or_placeholder(val):
                if val is None:
                    return True
                v = str(val).strip().lower()
                return v in _empty_markers

            # Always fill split reference fields so liturgi_core can read them by header
            ws_active.cell(row=dankoffer_row, column=2).value = dankoffer.get('book', '')
            ws_active.cell(row=dankoffer_row, column=3).value = dankoffer.get('chapter', '')
            ws_active.cell(row=dankoffer_row, column=4).value = dankoffer.get('verse_start', '')
            if dankoffer.get('verse_end'):
                ws_active.cell(row=dankoffer_row, column=5).value = dankoffer.get('verse_end', '')
            else:
                ws_active.cell(row=dankoffer_row, column=5).value = None

            b21_written = not _is_empty_or_placeholder(dankoffer.get('book'))
            c21_written = not _is_empty_or_placeholder(dankoffer.get('chapter'))
            d21_written = not _is_empty_or_placeholder(dankoffer.get('verse_start'))
            e21_written = True

            # Find or create a "Tekst" column and write the verse text from Dankoffer.xlsx
            tekst_col = None
            for col in range(2, 11):  # columns B to J
                header_val = str(ws_active.cell(row=header_row, column=col).value or '').strip().lower()
                if header_val in ('tekst', 'text'):
                    tekst_col = col
                    break
            if not tekst_col:
                # Use the first empty header cell from column I (9) onward
                for col in range(9, 13):
                    if _is_empty_or_placeholder(ws_active.cell(row=header_row, column=col).value):
                        ws_active.cell(row=header_row, column=col).value = 'Tekst'
                        tekst_col = col
                        break
            if tekst_col:
                ws_active.cell(row=dankoffer_row, column=tekst_col).value = dankoffer.get('verse_text', '')
            
            # Only show as auto_populated if something was actually written
            # If already_assigned, the verse was already there - don't show as "filled"
            any_written = b21_written or c21_written or d21_written or e21_written
            if any_written and not dankoffer.get('already_assigned'):
                alerts['auto_populated'].append(f'Dankoffer vers: {dankoffer["full_text"]}')
            
            # Build status detail
            status_parts = []
            if dankoffer.get('already_assigned'):
                status_parts.append('Dit vers was al toegewezen aan deze datum')
            elif dankoffer.get('marked_as_used'):
                status_parts.append('Nieuwe toewijzing toegevoegd aan Dankoffer.xlsx')
            
            if dankoffer.get('reset_needed'):
                status_parts.append('Alle verzen waren gebruikt → oudste verzen worden hergebruikt')
            
            status_parts.append(f'Rij {dankoffer["row_index"]} van {dankoffer["total_count"]} ({dankoffer["unused_count"]} resterend)')
            status_detail = ' • '.join(status_parts)
            
            dankoffer_info = {
                'verse': dankoffer['full_text'],
                'row_index': dankoffer['row_index'],
                'total_count': dankoffer['total_count'],
                'unused_count': dankoffer['unused_count'],
                'already_assigned': dankoffer.get('already_assigned', False),
                'reset_needed': dankoffer.get('reset_needed', False),
                'marked_as_used': dankoffer.get('marked_as_used', False),
                'mark_error': dankoffer.get('mark_error'),
                'status_detail': status_detail
            }
        else:
            alerts['not_found'].append('Geen Dankoffer verzen gevonden')
        
        # Save back to Dropbox with a dated filename
        output = BytesIO()
        wb.save(output)
        output.seek(0)
        
        save_name = f'Main Liturgy file {service_date.strftime("%Y%m%d")}.xlsx'
        save_path = f'{WORKING_FOLDER}/{save_name}'
        
        try:
            payload = output.getvalue()
            last_err = None
            for attempt in range(3):
                try:
                    dbx.files_upload(
                        payload,
                        save_path,
                        mode=dropbox.files.WriteMode.overwrite
                    )
                    last_err = None
                    break
                except Exception as e:
                    last_err = e
                    if '423' not in str(e):
                        raise
                    time.sleep(2)
            if last_err is not None:
                raise last_err
            # Remove the un-dated original so only the dated version remains
            try:
                dbx.files_delete_v2(WORKING_FILE_PATH)
            except Exception:
                pass
        except Exception as e:
            if '423' in str(e):
                return jsonify({'error': f'Kon bestand niet opslaan naar SharePoint: het bestand "{save_name}" is geopend in Excel of Excel Online. Sluit het bestand en probeer opnieuw.'}), 500
            return jsonify({'error': f'Kon bestand niet opslaan naar SharePoint: {str(e)}'}), 500
        
        return jsonify({
            'success': True,
            'service_date': service_date.strftime('%d-%m-%Y'),
            'saved_as': save_name,
            'alerts': alerts,
            'dankoffer_info': dankoffer_info,
            'message': f'Bestand bijgewerkt op SharePoint: {save_path}'
        })
        
    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({'error': str(e)}), 500


@app.route('/liturgie/preview-working-file', methods=['GET'])
def preview_working_file():
    """
    Preview what changes would be made to Main Liturgy file.xlsx in Dropbox working folder.
    """
    from openpyxl import load_workbook
    from io import BytesIO
    
    try:
        dbx = _get_dbx_liturgie()
        if not dbx:
            return jsonify({'error': 'Dropbox niet geconfigureerd'}), 500
        
        # Read file (latest dated version or selected/fallback)
        main_file_path = _resolve_main_liturgy_path(dbx, request.args.get('main_file'))
        try:
            resp = dbx.files_download(main_file_path)
            excel_bytes = resp[1].content
        except Exception as e:
            return jsonify({'error': f'Kon bestand niet laden: {str(e)}'}), 500
        
        wb = load_workbook(BytesIO(excel_bytes))
        
        # Get service date from Data sheet cell B3
        try:
            ws_data = wb['Data']
        except KeyError:
            return jsonify({'error': 'Data tab niet gevonden in Excel bestand'}), 400
            
        service_date_raw = ws_data.cell(row=3, column=2).value  # B3
        print(f'[Working File Preview] Data!B3 value: {repr(service_date_raw)}')
        if not service_date_raw:
            return jsonify({'error': f'Geen datum gevonden in Data!B3 (waarde: {repr(service_date_raw)})'}), 400
        
        # Use active sheet for reading current values
        ws = wb.active
            
        if isinstance(service_date_raw, str):
            try:
                service_date = datetime.strptime(service_date_raw, '%d-%m-%Y')
            except ValueError:
                service_date = datetime.strptime(service_date_raw, '%Y-%m-%d')
        else:
            service_date = service_date_raw
        
        # Build preview
        preview = {
            'service_date': service_date.strftime('%d-%m-%Y'),
            'current_values': {},
            'proposed_changes': {},
            'alerts': {'not_found': [], 'warnings': []}
        }
        
        # Current values
        field_rows = {
            'Voorganger': 4, 'OvD': 5, '1e Ontvangst': 6, 'Muzikanten': 7,
            'Voorzangers': 8, 'Beamer': 9, 'Geluid': 10, 'KND': 11, 'Tieners': 12
        }
        
        for field, legacy_row in field_rows.items():
            row = _duty_row(ws, field, legacy_row)
            val = str(ws.cell(row=row, column=2).value).strip() if ws.cell(row=row, column=2).value else ''
            preview['current_values'][field] = val
        
        # Tikkie current
        for row in range(1, ws.max_row + 1):
            label = str(ws.cell(row=row, column=1).value).strip().lower() if ws.cell(row=row, column=1).value else ''
            if 'tikkie' in label or 'qr_link' in label:
                val = str(ws.cell(row=row, column=2).value).strip() if ws.cell(row=row, column=2).value else ''
                preview['current_values']['Tikkie link'] = val
                break
        
        # Dankoffer current (book | chapter | verse_start | verse_end on the Dankoffer row)
        dankoffer_row = _find_dankoffer_row(ws)
        b21 = str(ws.cell(row=dankoffer_row, column=2).value).strip() if ws.cell(row=dankoffer_row, column=2).value else ''
        c21 = str(ws.cell(row=dankoffer_row, column=3).value).strip() if ws.cell(row=dankoffer_row, column=3).value else ''
        d21 = str(ws.cell(row=dankoffer_row, column=4).value).strip() if ws.cell(row=dankoffer_row, column=4).value else ''
        e21 = str(ws.cell(row=dankoffer_row, column=5).value).strip() if ws.cell(row=dankoffer_row, column=5).value else ''
        if b21 and c21 and d21:
            current_verse = f'{b21} {c21}:{d21}'
            if e21:
                current_verse += f'-{e21}'
            preview['current_values']['Dankoffer vers'] = current_verse
        else:
            preview['current_values']['Dankoffer vers'] = ''
        
        # Get proposed values from sources
        try:
            takenrooster_data = _get_takenrooster()
            takenrooster = takenrooster_data.get('entries', [])
            entry = None
            for tr_entry in takenrooster:
                entry_date = tr_entry.get('date')
                if entry_date and entry_date.date() == service_date.date():
                    entry = tr_entry
                    break
            if entry:
                print(f"[DEBUG] Takenrooster entry keys: {list(entry.keys())}")
                for field, key in [('Voorganger', 'predikant'), ('OvD', 'ovd'), ('1e Ontvangst', '1eo'),
                                   ('Muzikanten', 'muziek'), ('Voorzangers', 'voorzangers'),
                                   ('Beamer', 'beamer'), ('Geluid', 'multimedia'),
                                   ('KND', 'knd'), ('Tieners', 'tieners')]:
                    val = str(entry.get(key, '')).strip()
                    print(f"[DEBUG] {field} ({key}): '{val}'")
                    if val:
                        preview['proposed_changes'][field] = val
            else:
                preview['alerts']['not_found'].append('Geen dienst in takenrooster')
        except Exception as e:
            preview['alerts']['warnings'].append(f'Takenrooster fout: {str(e)}')
        
        try:
            reader = OutlookCollecteReader()
            if reader.is_authenticated():
                email_data = reader.fetch_collecte_data(target_date=service_date, since_days=60)
                url = email_data.get('dankoffer_url', '')
                if url:
                    preview['proposed_changes']['Tikkie link'] = url
                else:
                    preview['alerts']['not_found'].append('Tikkie niet gevonden')
            else:
                preview['alerts']['warnings'].append('Outlook niet geauthenticeerd')
        except Exception as e:
            preview['alerts']['warnings'].append(f'Tikkie fout: {str(e)}')
        
        try:
            dankoffer = _get_dankoffer_verse(dbx, service_date, mark_as_used=False)
            if dankoffer:
                preview['proposed_changes']['Dankoffer vers'] = dankoffer['full_text']
            else:
                preview['alerts']['not_found'].append('Dankoffer niet gevonden')
        except Exception as e:
            preview['alerts']['warnings'].append(f'Dankoffer fout: {str(e)}')
        
        return jsonify(preview)
        
    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({'error': str(e)}), 500




# =============================================================================
# Sender Campaign Routes - Updated 2026-05-14
# =============================================================================

@app.route('/fetch-ole-data', methods=['POST'])
@_password_required
def fetch_ole_data():
    """Fetch OLE preekroster data for a given date. Deployed: 2026-05-14 20:25"""
    data = request.get_json() or {}
    iso_date = data.get('date', '')
    print(f"[OLE Fetch] Received request for date: {iso_date}")

    if not iso_date:
        print("[OLE Fetch] Error: no date provided")
        return jsonify({'error': 'no date provided'}), 400

    try:
        selected_date = datetime.strptime(iso_date, '%Y-%m-%d')
        print(f"[OLE Fetch] Parsed date: {selected_date}")
    except ValueError as e:
        print(f"[OLE Fetch] Error parsing date: {e}")
        return jsonify({'error': 'invalid date format'}), 400

    try:
        from data_sources.preekroster_scraper import PreekrosterScraper
        scraper = PreekrosterScraper()
        print("[OLE Fetch] Scraper initialized - fixed import")

        # Fetch OLE data for the selected date
        ole_data = scraper.get_ole_service_for_date(selected_date)
        print(f"[OLE Fetch] OLE data retrieved: {ole_data}")

        # Also try to get QR code and Tikkie URL from recent emails
        qr_filename = None
        ole_url = None
        collecte_data = None

        try:
            from data_sources.email_reader import OutlookCollecteReader
            reader = OutlookCollecteReader()
            print("[OLE Fetch] Outlook collecte reader initialized")
            # Fetch collecte data for the selected date (OLE email first, then Tikkie fallback)
            collecte_data = reader.fetch_collecte_data(target_date=selected_date, since_days=60)
            print(f"[OLE Fetch] Collecte data: {collecte_data}")
            if collecte_data:
                qr_filename = collecte_data.get('ole_qr')
                ole_url = collecte_data.get('ole_url')
                print(f"[OLE Fetch] Email QR filename: {qr_filename}, URL: {ole_url}")
        except Exception as e:
            print(f"[OLE Fetch] Email fetch error: {e}")
            import traceback
            traceback.print_exc()

        # Translate location code to full name
        location_code = ole_data.get('location', '')
        location_names = {
            'AM': 'Kerkgebouw in Amstelveen',
            'DH': 'Marcuskerk in Den Haag',
            'TB': 'Pauluskerk te Tilburg'
        }
        location_full = location_names.get(location_code, location_code)

        # Fetch thema, bijbeltekst, youtube, liturgie and collecte from GKIN website
        thema = ''
        bible_verse = ''
        youtube_link = ''
        liturgie_url = ''
        qr_image_b64 = ''
        collecte_ovv = ''
        try:
            from data_sources.gkin_ole_scraper import GKINOLEScraper
            scraper = GKINOLEScraper()
            web_data = scraper.fetch_for_date(selected_date)
            if not web_data.get('not_found'):
                thema = web_data.get('thema', '')
                bible_verse = web_data.get('bible_verse', '')
                youtube_link = web_data.get('youtube_link', '')
                liturgie_url = web_data.get('liturgie_url', '')
                qr_image_b64 = web_data.get('qr_image_b64', '')
                # QR from website overrides local file
                if web_data.get('qr_image_url'):
                    qr_filename = web_data['qr_image_url']
                # Override predikant/location/time from website if better
                if web_data.get('predikant') and not ole_data.get('predikant'):
                    ole_data['predikant'] = web_data['predikant']
                if web_data.get('location_code'):
                    location_code = web_data['location_code']
                    location_full = location_names.get(location_code, web_data.get('location', location_full))
                if web_data.get('time'):
                    ole_data['time'] = web_data['time']
                if web_data.get('collecte_url') and not ole_url:
                    ole_url = web_data['collecte_url']
                collecte_ovv = web_data.get('collecte_ovv', '')
                print(f"[OLE Fetch] Website data: thema={thema!r}, bible={bible_verse!r}, yt={youtube_link!r}, liturgie={liturgie_url!r}, qr_b64={bool(qr_image_b64)}, ovv={collecte_ovv!r}")
            else:
                print(f"[OLE Fetch] No OLE article found on GKIN website for {selected_date.strftime('%d-%m-%Y')}")
        except Exception as e:
            print(f"[OLE Fetch] Website scrape error: {e}")
            import traceback; traceback.print_exc()

        # Fallback: use email QR base64 if website scraper found no QR image
        if not qr_image_b64 and collecte_data:
            qr_image_b64 = collecte_data.get('ole_qr_b64', '')

        # Fallback: use OLE mededeling / weblinks email for YouTube, thema, bible verse
        if not youtube_link or not thema or not bible_verse:
            try:
                ole_meded_data = reader.fetch_ole_mededeling(target_date=selected_date, since_days=60)
                print(f"[OLE Fetch] OLE mededeling data: {ole_meded_data}")
                if ole_meded_data:
                    if not youtube_link:
                        youtube_link = ole_meded_data.get('youtube_link', '')
                    if not thema:
                        thema = ole_meded_data.get('thema', '')
                    if not bible_verse:
                        bible_verse = ole_meded_data.get('bible_verse', '')
            except Exception as e:
                print(f"[OLE Fetch] OLE mededeling fetch error: {e}")
                import traceback; traceback.print_exc()

        # Fallback 3: use YouTube link from Takenrooster OPMERKING column
        if not youtube_link:
            try:
                taken = _get_takenrooster()
                for tr_entry in taken.get('entries', []):
                    tr_date = tr_entry.get('date')
                    if tr_date and hasattr(tr_date, 'date'):
                        tr_date = tr_date.date()
                    if tr_date == selected_date.date() and tr_entry.get('youtube_link'):
                        youtube_link = tr_entry['youtube_link']
                        print(f"[OLE Fetch] YouTube link from Takenrooster: {youtube_link}")
                        break
            except Exception as e:
                print(f"[OLE Fetch] Takenrooster fallback error: {e}")
                import traceback; traceback.print_exc()

        result = {
            'ole_predikant': ole_data.get('predikant', ''),
            'ole_location_code': location_code,
            'ole_location': location_full,
            'ole_time': ole_data.get('time', '10:00'),
            'ole_qr': qr_filename,
            'ole_qr_b64': qr_image_b64,
            'ole_url': ole_url,
            'ole_thema': thema,
            'ole_bible_verse': bible_verse,
            'ole_youtube_link': youtube_link,
            'ole_liturgie_url': liturgie_url,
            'ole_collecte_ovv': collecte_ovv,
            'success': True
        }
        print(f"[OLE Fetch] Returning result: {result}")
        return jsonify(result)

    except Exception as e:
        print(f"[OLE Fetch] Error: {e}")
        import traceback
        traceback.print_exc()
        return jsonify({'error': str(e)}), 500


@app.route('/sharepoint-public-link', methods=['POST'])
@_password_required
def sharepoint_public_link():
    """Convert a SharePoint file-browser URL into an anonymous 'Anyone' share link."""
    import requests as _req
    from urllib.parse import urlparse, parse_qs, unquote, quote as _quote
    from data_sources import graph_client as g

    data = request.get_json(force=True) or {}
    raw_url = (data.get('url') or '').strip()
    if 'sharepoint.com' not in raw_url:
        return jsonify({'url': raw_url})

    try:
        qs = parse_qs(urlparse(raw_url).query)
        item_path = unquote((qs.get('id') or qs.get('RootFolder') or [''])[0])
        if not item_path.startswith('/sites/'):
            return jsonify({'url': raw_url})
        parts = item_path.split('/')
        site_path = '/'.join(parts[:3])            # /sites/<name>
        library   = parts[3] if len(parts) > 3 else ''
        doc_path  = '/' + '/'.join(parts[4:])      # path inside the library
        host = urlparse(raw_url).netloc

        h = g._headers()
        site = _req.get(f'{g.GRAPH_ROOT}/sites/{host}:{site_path}', headers=h, timeout=30)
        site.raise_for_status()
        site_id = site.json()['id']

        drives = _req.get(f'{g.GRAPH_ROOT}/sites/{site_id}/drives', headers=h, timeout=30).json().get('value', [])
        lib_alias = 'Documents' if library.lower() in ('shared documents', 'gedeelde documenten') else library
        drive_id = next((d['id'] for d in drives if d.get('name') == lib_alias), drives[0]['id'] if drives else '')
        if not drive_id:
            return jsonify({'error': 'document library niet gevonden'}), 404

        cl = _req.post(f"{g.GRAPH_ROOT}/drives/{drive_id}/root:{_quote(doc_path)}:/createLink",
                       json={'type': 'view', 'scope': 'anonymous'}, headers=h, timeout=30)
        if cl.status_code >= 400:
            return jsonify({'error': cl.json().get('error', {}).get('message', cl.status_code)}), 400
        return jsonify({'url': cl.json().get('link', {}).get('webUrl', raw_url)})
    except Exception as e:
        return jsonify({'error': str(e)}), 500


@app.route('/campaign')
@_password_required
def campaign_index():
    """Render the campaign template selection page."""
    return render_template('campaign_select.html')


@app.route('/campaign-iframe')
@_password_required
def campaign_iframe():
    """Compact campaign template selection for iframe embedding."""
    return render_template('campaign-select-iframe.html')


@app.route('/campaign/ole')
@_password_required
def campaign_ole():
    """Render the OLE Sender campaign generator page."""
    taken = _get_takenrooster()
    dutch_months = ['januari', 'februari', 'maart', 'april', 'mei', 'juni',
                    'juli', 'augustus', 'september', 'oktober', 'november', 'december']
    dutch_days = ['maandag', 'dinsdag', 'woensdag', 'donderdag', 'vrijdag', 'zaterdag', 'zondag']
    today = datetime.now().date()
    dates = []
    for entry in taken['entries']:
        d = entry['date']
        d_date = d.date() if hasattr(d, 'date') else d
        if d_date < today:
            continue
        label = f"{dutch_days[d.weekday()]} {d.day} {dutch_months[d.month - 1]} {d.year}"
        dates.append({
            'value': d.strftime('%Y-%m-%d'),
            'label': label,
            'day_idx':   d.weekday(),
            'month_idx': d.month - 1,
            'day_num':   d.day,
            'year':      d.year,
            'suffix':    '',
            'predikant': '',
            'ovd': entry.get('ovd', ''),
            'beamer': entry.get('beamer', ''),
            'voorzangers': entry.get('voorzangers', ''),
        })
    template = 'campaign-ole-iframe.html' if request.path == '/campaign-iframe/ole' else 'campaign.html'
    return render_template(template, dates=dates)


@app.route('/campaign-iframe/ole')
@_password_required
def campaign_ole_iframe():
    return campaign_ole()


@app.route('/campaign/preview', methods=['POST'])
@_password_required
def campaign_preview():
    """Generate campaign preview."""
    from sender_campaign import SenderCampaignGenerator
    
    data = request.get_json() or {}
    iso_date = data.get('date', '')
    if not iso_date:
        return jsonify({'error': 'no date'}), 400
    
    try:
        selected_date = datetime.strptime(iso_date, '%Y-%m-%d')
    except ValueError:
        return jsonify({'error': 'invalid date format'}), 400
    
    try:
        taken = _get_takenrooster()
        entry = None
        for e in taken['entries']:
            e_date = e['date'].date() if hasattr(e['date'], 'date') else e['date']
            if e_date == selected_date.date():
                entry = e
                break
        
        if not entry:
            return jsonify({'error': f'No rooster entry for {iso_date}'}), 404
        
        reader = DropboxExcelReader()
        meded = reader.get_mededelingen(mededelingen_date=selected_date)
        
        # OLE fields
        theme = data.get('theme', '')
        bible_verse = data.get('bible_verse', '')
        youtube_link = data.get('youtube_link', '')
        liturgie_url = data.get('liturgie_url', '')
        collecte_url = data.get('collecte_url', '')
        qr_image_url = data.get('qr_image_url', '')
        ole_location = data.get('ole_location', '')
        ole_time = data.get('ole_time', '10:00')
        ole_predikant = data.get('ole_predikant', '')
        collecte_ovv = data.get('collecte_ovv', '')
        second_qr_text = data.get('second_qr_text', '')
        second_qr_image = data.get('second_qr_image', '')
        
        predikant_to_use = ole_predikant if ole_predikant else entry.get('predikant', '')
        
        generator = SenderCampaignGenerator()
        html_content = generator.generate_html(
            service_date=selected_date,
            predikant=predikant_to_use,
            theme=theme,
            bible_verse=bible_verse,
            youtube_link=youtube_link,
            liturgie_url=liturgie_url,
            collecte_url=collecte_url,
            qr_image_url=qr_image_url,
            ole_location=ole_location,
            ole_time=ole_time,
            collecte_ovv=collecte_ovv,
            second_qr_text=second_qr_text,
            second_qr_image=second_qr_image
        )
        
        nl_months = ['januari', 'februari', 'maart', 'april', 'mei', 'juni',
                     'juli', 'augustus', 'september', 'oktober', 'november', 'december']
        nl_days = ['maandag', 'dinsdag', 'woensdag', 'donderdag', 'vrijdag', 'zaterdag', 'zondag']
        date_str = f"{selected_date.day} {nl_months[selected_date.month - 1]} {selected_date.year}"
        day_name = nl_days[selected_date.weekday()]
        time_clean = (ole_time if ole_time else '10:00').replace('u', '').replace('U', '')
        
        return jsonify({
            'date': date_str,
            'predikant': predikant_to_use,
            'location': ole_location,
            'time': time_clean,
            'subject': f"GKIN (OLE): Online Landelijke Eredienst {day_name} {date_str}, {time_clean}u",
            'html_preview': html_content,
            'success': True
        })
        
    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({'error': str(e)}), 500


@app.route('/campaign/ole/am-template', methods=['POST'])
@_password_required
def campaign_ole_am_template():
    """Generate AM OLE announcement email template with liturgie attachment reminder."""
    from sender_campaign import SenderCampaignGenerator

    data = request.get_json() or {}
    iso_date = data.get('date', '')
    if not iso_date:
        return jsonify({'error': 'no date'}), 400

    try:
        selected_date = datetime.strptime(iso_date, '%Y-%m-%d')
    except ValueError:
        return jsonify({'error': 'invalid date format'}), 400

    try:
        taken = _get_takenrooster()
        entry = None
        for e in taken['entries']:
            e_date = e['date'].date() if hasattr(e['date'], 'date') else e['date']
            if e_date == selected_date.date():
                entry = e
                break

        if not entry:
            return jsonify({'error': f'No rooster entry for {iso_date}'}), 404

        theme = data.get('theme', '')
        bible_verse = data.get('bible_verse', '')
        youtube_link = data.get('youtube_link', '')
        liturgie_url = data.get('liturgie_url', '')
        collecte_url = data.get('collecte_url', '')
        qr_image_url = data.get('qr_image_url', '')
        ole_location = data.get('ole_location', '')
        ole_time = data.get('ole_time', '10:00')
        ole_predikant = data.get('ole_predikant', '')
        collecte_ovv = data.get('collecte_ovv', '')
        recipient_name = data.get('recipient_name', 'Monica')
        second_qr_text = data.get('second_qr_text', '')
        second_qr_image = data.get('second_qr_image', '')

        predikant_to_use = ole_predikant if ole_predikant else entry.get('predikant', '')

        generator = SenderCampaignGenerator()
        text_content = generator.generate_am_ole_email(
            service_date=selected_date,
            predikant=predikant_to_use,
            theme=theme,
            bible_verse=bible_verse,
            youtube_link=youtube_link,
            liturgie_url=liturgie_url,
            collecte_url=collecte_url,
            ole_location=ole_location,
            ole_time=ole_time,
            collecte_ovv=collecte_ovv,
            recipient_name=recipient_name,
            second_qr_text=second_qr_text,
            second_qr_image=second_qr_image
        )

        nl_months = ['januari', 'februari', 'maart', 'april', 'mei', 'juni',
                     'juli', 'augustus', 'september', 'oktober', 'november', 'december']
        date_str = f"{selected_date.day} {nl_months[selected_date.month - 1]} {selected_date.year}"
        time_clean = (ole_time if ole_time else '10:00').replace('u', '').replace('U', '')

        return jsonify({
            'date': date_str,
            'predikant': predikant_to_use,
            'location': ole_location,
            'time': time_clean,
            'subject': f"GKIN OLE {date_str}",
            'text_preview': text_content,
            'success': True,
            'to_email': 'scribagkin@gmail.com',
            'cc_email': 'vega.hardono@outlook.com',
            'note': 'Vergeet niet de QR code en liturgie als bijlage toe te voegen aan de e-mail.'
        })

    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({'error': str(e)}), 500


@app.route('/campaign/ole/am-eml', methods=['POST'])
@_password_required
def campaign_ole_am_eml():
    """Generate AM OLE announcement email as a .eml draft with inline QR image."""
    from sender_campaign import SenderCampaignGenerator

    data = request.get_json() or {}
    iso_date = data.get('date', '')
    if not iso_date:
        return jsonify({'error': 'no date'}), 400

    try:
        selected_date = datetime.strptime(iso_date, '%Y-%m-%d')
    except ValueError:
        return jsonify({'error': 'invalid date format'}), 400

    try:
        taken = _get_takenrooster()
        entry = None
        for e in taken['entries']:
            e_date = e['date'].date() if hasattr(e['date'], 'date') else e['date']
            if e_date == selected_date.date():
                entry = e
                break

        if not entry:
            return jsonify({'error': f'No rooster entry for {iso_date}'}), 404

        theme = data.get('theme', '')
        bible_verse = data.get('bible_verse', '')
        youtube_link = data.get('youtube_link', '')
        liturgie_url = data.get('liturgie_url', '')
        collecte_url = data.get('collecte_url', '')
        qr_image_url = data.get('qr_image_url', '')
        ole_location = data.get('ole_location', '')
        ole_time = data.get('ole_time', '10:00')
        ole_predikant = data.get('ole_predikant', '')
        collecte_ovv = data.get('collecte_ovv', '')
        recipient_name = data.get('recipient_name', 'Monica')
        to_email = data.get('to_email', 'scribagkin@gmail.com')
        cc_email = data.get('cc_email', 'vega.hardono@outlook.com')

        # Resolve /uploads/ QR URL to a local filesystem path
        if qr_image_url and qr_image_url.startswith('/uploads/'):
            qr_image_url = os.path.join(UPLOAD_DIR, qr_image_url.replace('/uploads/', '').lstrip('/'))

        predikant_to_use = ole_predikant if ole_predikant else entry.get('predikant', '')

        generator = SenderCampaignGenerator()
        eml_bytes = generator.generate_am_ole_eml(
            service_date=selected_date,
            predikant=predikant_to_use,
            theme=theme,
            bible_verse=bible_verse,
            youtube_link=youtube_link,
            liturgie_url=liturgie_url,
            collecte_url=collecte_url,
            qr_image_url=qr_image_url,
            ole_location=ole_location,
            ole_time=ole_time,
            collecte_ovv=collecte_ovv,
            recipient_name=recipient_name,
            to_email=to_email,
            cc_email=cc_email
        )

        date_str = selected_date.strftime('%Y-%m-%d')
        filename = f"GKIN OLE {date_str}.eml"

        return Response(
            eml_bytes,
            mimetype='message/rfc822',
            headers={
                'Content-Disposition': f'attachment; filename="{filename}"',
                'Content-Length': str(len(eml_bytes))
            }
        )

    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({'error': str(e)}), 500


@app.route('/campaign/ole/am-combined', methods=['POST'])
@_password_required
def campaign_ole_am_combined():
    """Return AM OLE email text fields and a base64 .eml in one request."""
    from sender_campaign import SenderCampaignGenerator

    data = request.get_json() or {}
    iso_date = data.get('date', '')
    if not iso_date:
        return jsonify({'error': 'no date'}), 400

    try:
        selected_date = datetime.strptime(iso_date, '%Y-%m-%d')
    except ValueError:
        return jsonify({'error': 'invalid date format'}), 400

    try:
        taken = _get_takenrooster()
        entry = None
        for e in taken['entries']:
            e_date = e['date'].date() if hasattr(e['date'], 'date') else e['date']
            if e_date == selected_date.date():
                entry = e
                break

        if not entry:
            return jsonify({'error': f'No rooster entry for {iso_date}'}), 404

        theme = data.get('theme', '')
        bible_verse = data.get('bible_verse', '')
        youtube_link = data.get('youtube_link', '')
        liturgie_url = data.get('liturgie_url', '')
        collecte_url = data.get('collecte_url', '')
        qr_image_url = data.get('qr_image_url', '')
        ole_location = data.get('ole_location', '')
        ole_time = data.get('ole_time', '10:00')
        ole_predikant = data.get('ole_predikant', '')
        collecte_ovv = data.get('collecte_ovv', '')
        recipient_name = data.get('recipient_name', 'Monica')
        to_email = data.get('to_email', 'scribagkin@gmail.com')
        cc_email = data.get('cc_email', 'vega.hardono@outlook.com')

        # Resolve /uploads/ QR URL to a local filesystem path
        if qr_image_url and qr_image_url.startswith('/uploads/'):
            qr_image_url = os.path.join(UPLOAD_DIR, qr_image_url.replace('/uploads/', '').lstrip('/'))

        predikant_to_use = ole_predikant if ole_predikant else entry.get('predikant', '')

        generator = SenderCampaignGenerator()
        text_content = generator.generate_am_ole_email(
            service_date=selected_date,
            predikant=predikant_to_use,
            theme=theme,
            bible_verse=bible_verse,
            youtube_link=youtube_link,
            liturgie_url=liturgie_url,
            collecte_url=collecte_url,
            ole_location=ole_location,
            ole_time=ole_time,
            collecte_ovv=collecte_ovv,
            recipient_name=recipient_name
        )

        eml_bytes = generator.generate_am_ole_eml(
            service_date=selected_date,
            predikant=predikant_to_use,
            theme=theme,
            bible_verse=bible_verse,
            youtube_link=youtube_link,
            liturgie_url=liturgie_url,
            collecte_url=collecte_url,
            qr_image_url=qr_image_url,
            ole_location=ole_location,
            ole_time=ole_time,
            collecte_ovv=collecte_ovv,
            recipient_name=recipient_name,
            to_email=to_email,
            cc_email=cc_email
        )

        nl_months = ['januari', 'februari', 'maart', 'april', 'mei', 'juni',
                     'juli', 'augustus', 'september', 'oktober', 'november', 'december']
        date_str = f"{selected_date.day} {nl_months[selected_date.month - 1]} {selected_date.year}"
        time_clean = (ole_time if ole_time else '10:00').replace('u', '').replace('U', '')

        return jsonify({
            'success': True,
            'date': date_str,
            'predikant': predikant_to_use,
            'location': ole_location,
            'time': time_clean,
            'subject': f"GKIN OLE {date_str}",
            'text_preview': text_content,
            'to_email': to_email,
            'cc_email': cc_email,
            'eml_base64': base64.b64encode(eml_bytes).decode('utf-8'),
            'eml_filename': f"GKIN OLE {iso_date}.eml",
            'note': 'Vergeet niet de liturgie als bijlage toe te voegen aan de e-mail. De QR code zit al in de .eml.'
        })

    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({'error': str(e)}), 500


@app.route('/campaign/lists', methods=['GET'])
@_password_required
def campaign_lists():
    """Return available Sender subscriber lists."""
    from sender_campaign import SenderCampaignGenerator
    try:
        gen = SenderCampaignGenerator()
        lists = gen.get_lists()
        print(f"[Campaign Lists] Raw groups: {lists[:2] if lists else lists}")
        return jsonify({'success': True, 'lists': lists})
    except Exception as e:
        return jsonify({'success': False, 'error': str(e)}), 500


@app.route('/campaign/create', methods=['POST'])
@_password_required
def campaign_create():
    """Create the Sender campaign."""
    from sender_campaign import SenderCampaignGenerator
    
    data = request.get_json() or {}
    iso_date = data.get('date', '')
    subject = data.get('subject', '')
    preview_text = data.get('preview_text', '')
    name = data.get('name', '')
    scheduled_at_input = data.get('scheduled_at', None)
    list_ids = data.get('list_ids', None)
    
    if not iso_date:
        return jsonify({'error': 'no date'}), 400
    
    try:
        selected_date = datetime.strptime(iso_date, '%Y-%m-%d')
    except ValueError:
        return jsonify({'error': 'invalid date format'}), 400
    
    try:
        taken = _get_takenrooster()
        entry = None
        for e in taken['entries']:
            e_date = e['date'].date() if hasattr(e['date'], 'date') else e['date']
            if e_date == selected_date.date():
                entry = e
                break
        
        if not entry:
            return jsonify({'error': f'No rooster entry for {iso_date}'}), 404
        
        reader = DropboxExcelReader()
        meded = reader.get_mededelingen(mededelingen_date=selected_date)
        
        # OLE fields
        theme = data.get('theme', '')
        bible_verse = data.get('bible_verse', '')
        youtube_link = data.get('youtube_link', '')
        liturgie_url = data.get('liturgie_url', '')
        collecte_url = data.get('collecte_url', '')
        qr_image_url = data.get('qr_image_url', '')
        ole_location = data.get('ole_location', '')
        ole_time = data.get('ole_time', '10:00')
        ole_predikant = data.get('ole_predikant', '')
        collecte_ovv = data.get('collecte_ovv', '')
        
        predikant_to_use = ole_predikant if ole_predikant else entry.get('predikant', '')
        
        generator = SenderCampaignGenerator()
        html_content = generator.generate_html(
            service_date=selected_date,
            predikant=predikant_to_use,
            theme=theme,
            bible_verse=bible_verse,
            youtube_link=youtube_link,
            liturgie_url=liturgie_url,
            collecte_url=collecte_url,
            qr_image_url=qr_image_url,
            ole_location=ole_location,
            ole_time=ole_time,
            collecte_ovv=collecte_ovv,
            second_qr_text=data.get('second_qr_text', ''),
            second_qr_image=data.get('second_qr_image', '')
        )
        
        nl_months = ['januari', 'februari', 'maart', 'april', 'mei', 'juni',
                     'juli', 'augustus', 'september', 'oktober', 'november', 'december']
        nl_days = ['maandag', 'dinsdag', 'woensdag', 'donderdag', 'vrijdag', 'zaterdag', 'zondag']
        date_str = f"{selected_date.day} {nl_months[selected_date.month - 1]} {selected_date.year}"
        day_name = nl_days[selected_date.weekday()]
        time_clean = (ole_time if ole_time else '10:00').replace('u', '').replace('U', '')
        
        # Use scheduled_at from frontend if provided
        scheduled_at = scheduled_at_input if scheduled_at_input else None
        
        result = generator.create_campaign(
            name=name or f"OLE {selected_date.strftime('%d-%m-%Y')}",
            subject=subject or f"GKIN (OLE): Online Landelijke Eredienst {day_name} {date_str}, {time_clean}u",
            html_content=html_content,
            scheduled_at=scheduled_at,
            list_ids=list_ids if list_ids else None,
            preheader=preview_text
        )
        
        if 'error' in result:
            error_msg = result['error']
            if result.get('details'):
                import json
                details = result['details']
                error_msg += f" - Details: {json.dumps(details)}"
            return jsonify({'success': False, 'error': error_msg}), 500
        
        return jsonify({
            'success': True,
            'campaign_id': result.get('data', {}).get('id', 'unknown'),
            'name': name,
            'subject': subject,
            'scheduled': result.get('scheduled', False),
            'schedule_time': result.get('schedule_time', ''),
            'schedule_error': result.get('schedule_error', '')
        })
        
    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({'error': str(e)}), 500


@app.route('/upload-to-sender', methods=['POST'])
@_password_required
def upload_to_sender():
    """Upload file to Sender."""
    from sender_campaign import SenderCampaignGenerator
    
    data = request.get_json() or {}
    local_path = data.get('local_path', '')
    
    if not local_path:
        return jsonify({'success': False, 'error': 'No path provided'}), 400
    
    if local_path.startswith('/uploads/'):
        filename = local_path.replace('/uploads/', '')
        full_path = os.path.join(UPLOAD_DIR, filename)
    elif os.path.exists(local_path):
        full_path = local_path
    else:
        full_path = os.path.join(UPLOAD_DIR, local_path)
    
    if not os.path.exists(full_path):
        return jsonify({'success': False, 'error': f'File not found: {full_path}'}), 404
    
    try:
        generator = SenderCampaignGenerator()
        result = generator.upload_file(full_path)
        
        if result.get('success'):
            return jsonify({'success': True, 'url': result['url'], 'file_id': result['file_id']})
        else:
            return jsonify({'success': False, 'error': result.get('error', 'Upload failed')}), 500
    except Exception as e:
        return jsonify({'success': False, 'error': str(e)}), 500


@app.route('/campaign/upload-liturgie', methods=['POST'])
@_password_required
def campaign_upload_liturgie():
    """Upload a liturgie file to Dropbox and return a public shared link URL."""
    if 'file' not in request.files:
        return jsonify({'success': False, 'error': 'No file provided'}), 400
    f = request.files['file']
    if not f.filename:
        return jsonify({'success': False, 'error': 'Empty filename'}), 400
    import werkzeug.utils
    safe_name = werkzeug.utils.secure_filename(f.filename)
    file_bytes = f.read()
    try:
        import dropbox as _dropbox
        from dropbox.exceptions import ApiError as _DbxApiError
        dbx = _dropbox.Dropbox(
            oauth2_refresh_token=DROPBOX_REFRESH_L,
            app_key=DROPBOX_APP_KEY_L,
            app_secret=DROPBOX_APP_SECRET_L,
        )
        dropbox_path = f"/# Kerkbode GKIN Amstelveen/OLE-Liturgie/{safe_name}"
        dbx.files_upload(file_bytes, dropbox_path, mode=_dropbox.files.WriteMode.overwrite)
        # Get or create shared link (legacy API, no sharing.write scope needed)
        try:
            link_meta = dbx.sharing_create_shared_link(dropbox_path)
        except _DbxApiError:
            links = dbx.sharing_list_shared_links(path=dropbox_path, direct_only=True)
            link_meta = links.links[0] if links.links else None
        if not link_meta:
            return jsonify({'success': False, 'error': 'Could not create Dropbox shared link'}), 500
        raw = link_meta.url
        url = raw.replace('www.dropbox.com', 'dl.dropboxusercontent.com').replace('?dl=0', '').replace('?dl=1', '') + '?dl=1'
        return jsonify({'success': True, 'url': url})
    except Exception as e:
        return jsonify({'success': False, 'error': str(e)}), 500


def _normalize_salutation(name: str) -> str:
    """Lowercase the salutation prefix (ds./zr./br./mw./dhr./dr.) in a predikant name."""
    import re as _re
    return _re.sub(
        r'^(Ds|Zr|Br|Mw|Dhr|Dr)\.',
        lambda m: m.group(0).lower(),
        (name or '').strip(),
        flags=_re.IGNORECASE
    )


@app.route('/fetch-pm-data', methods=['POST'])
@_password_required
def fetch_pm_data():
    """Fetch AM predikant, OLE location/predikant, youtube link and preek URL for a given date."""
    data = request.get_json() or {}
    iso_date = data.get('date', '')
    if not iso_date:
        return jsonify({'error': 'no date provided'}), 400
    try:
        selected_date = datetime.strptime(iso_date, '%Y-%m-%d')
    except ValueError:
        return jsonify({'error': 'invalid date format'}), 400
    try:
        from data_sources.preekroster_scraper import PreekrosterScraper
        from data_sources.gkin_ole_scraper import GKINOLEScraper
        scraper = PreekrosterScraper()
        # AM predikant — from takenrooster
        taken = _get_takenrooster()
        am_predikant = ''
        for entry in taken['entries']:
            e_date = entry['date'].date() if hasattr(entry['date'], 'date') else entry['date']
            if e_date == selected_date.date():
                am_predikant = _normalize_salutation(entry.get('predikant', ''))
                break
        # OLE location + predikant — from preekroster
        ole_data = scraper.get_ole_service_for_date(selected_date)
        location_code = ole_data.get('location', '').strip().upper()
        ole_predikant = _normalize_salutation(ole_data.get('predikant', ''))
        # YouTube link + preek URL — from gkin.org website
        youtube_link = ''
        preek_url = ''
        try:
            web = GKINOLEScraper().fetch_for_date(selected_date)
            if web and not web.get('not_found'):
                youtube_link = web.get('youtube_link', '')
                preek_url = web.get('preek_url', '')
                # Also use website predikant if preekroster didn't return one
                if not ole_predikant and web.get('predikant'):
                    ole_predikant = _normalize_salutation(web.get('predikant', ''))
                # And website location (e.g. region code from preek filename) if preekroster missed it
                if not location_code and (web.get('location_code') or web.get('location')):
                    location_code = (web.get('location_code') or web.get('location', '')).strip().upper()
        except Exception as web_err:
            print(f'[fetch-pm-data] Website fetch error: {web_err}')
        # Fallback: YouTube link from the OLE mededeling email (sent days before the service)
        if not youtube_link:
            try:
                from data_sources.email_reader import OutlookCollecteReader
                meded = OutlookCollecteReader().fetch_ole_mededeling(target_date=selected_date, since_days=60)
                if meded and meded.get('youtube_link'):
                    youtube_link = meded['youtube_link']
            except Exception as e:
                print(f'[fetch-pm-data] OLE mededeling fallback error: {e}')
        # Fallback: YouTube link from takenrooster OPMERKING column (OLE Sundays)
        if not youtube_link:
            try:
                for tr_entry in taken.get('entries', []):
                    tr_date = tr_entry.get('date')
                    if tr_date and hasattr(tr_date, 'date'):
                        tr_date = tr_date.date()
                    if tr_date == selected_date.date() and tr_entry.get('youtube_link'):
                        youtube_link = tr_entry['youtube_link']
                        break
            except Exception as e:
                print(f'[fetch-pm-data] Takenrooster youtube fallback error: {e}')
        return jsonify({
            'success': True,
            'am_predikant': am_predikant,
            'ole_location': location_code,
            'ole_predikant': ole_predikant,
            'ole_time': ole_data.get('time', ''),
            'youtube_link': youtube_link,
            'preek_ole_url': preek_url,
        })
    except Exception as e:
        import traceback; traceback.print_exc()
        return jsonify({'error': str(e)}), 500


@app.route('/campaign/pm')
@_password_required
def campaign_pm():
    """Render the Preek & Mededelingen Sender campaign generator page."""
    taken = _get_takenrooster()
    dutch_months = ['januari', 'februari', 'maart', 'april', 'mei', 'juni',
                    'juli', 'augustus', 'september', 'oktober', 'november', 'december']
    dutch_days = ['maandag', 'dinsdag', 'woensdag', 'donderdag', 'vrijdag', 'zaterdag', 'zondag']
    today = datetime.now().date()
    from datetime import timedelta as _td
    cutoff = today - _td(days=7)
    dates = []
    for entry in taken['entries']:
        d = entry['date']
        d_date = d.date() if hasattr(d, 'date') else d
        if d_date < cutoff:
            continue
        past_marker = ' (afgelopen)' if d_date < today else ''
        label = f"{dutch_days[d.weekday()]} {d.day} {dutch_months[d.month - 1]} {d.year}{past_marker}"
        dates.append({
            'value': d.strftime('%Y-%m-%d'),
            'label': label,
            'day_idx':   d.weekday(),
            'month_idx': d.month - 1,
            'day_num':   d.day,
            'year':      d.year,
            'suffix':    past_marker,
            'predikant': entry.get('predikant', ''),
            'ovd': entry.get('ovd', ''),
            'beamer': entry.get('beamer', ''),
            'voorzangers': entry.get('voorzangers', ''),
        })
    template = 'campaign-pm-iframe.html' if request.path == '/campaign-iframe/pm' else 'campaign_pm.html'
    return render_template(template, dates=dates)


@app.route('/campaign-iframe/pm')
@_password_required
def campaign_pm_iframe():
    return campaign_pm()


@app.route('/campaign/pm/preview', methods=['POST'])
@_password_required
def campaign_pm_preview():
    """Generate Preek & Mededelingen campaign preview."""
    from sender_campaign import SenderCampaignGenerator
    data = request.get_json() or {}
    iso_date = data.get('date', '')
    if not iso_date:
        return jsonify({'error': 'no date'}), 400
    try:
        selected_date = datetime.strptime(iso_date, '%Y-%m-%d')
    except ValueError:
        return jsonify({'error': 'invalid date format'}), 400
    try:
        generator = SenderCampaignGenerator()
        html_content = generator.generate_pm_html(
            service_date=selected_date,
            am_predikant=data.get('am_predikant', ''),
            mededelingen_url=data.get('mededelingen_url', ''),
            preek_am_url=data.get('preek_am_url', ''),
            ole_location=data.get('ole_location', ''),
            ole_predikant=data.get('ole_predikant', ''),
            youtube_link=data.get('youtube_link', ''),
            preek_ole_url=data.get('preek_ole_url', ''),
        )
        return jsonify({'success': True, 'html_preview': html_content})
    except Exception as e:
        import traceback; traceback.print_exc()
        return jsonify({'error': str(e)}), 500


@app.route('/campaign/pm/create', methods=['POST'])
@_password_required
def campaign_pm_create():
    """Create the Preek & Mededelingen Sender campaign."""
    from sender_campaign import SenderCampaignGenerator
    data = request.get_json() or {}
    iso_date = data.get('date', '')
    subject = data.get('subject', '')
    name = data.get('name', '')
    scheduled_at = data.get('scheduled_at', None)
    list_ids = data.get('list_ids', None)
    if not iso_date:
        return jsonify({'error': 'no date'}), 400
    try:
        selected_date = datetime.strptime(iso_date, '%Y-%m-%d')
    except ValueError:
        return jsonify({'error': 'invalid date format'}), 400
    try:
        nl_months = ['januari', 'februari', 'maart', 'april', 'mei', 'juni',
                     'juli', 'augustus', 'september', 'oktober', 'november', 'december']
        date_str = f"{selected_date.day} {nl_months[selected_date.month - 1]} {selected_date.year}"
        generator = SenderCampaignGenerator()
        html_content = generator.generate_pm_html(
            service_date=selected_date,
            am_predikant=data.get('am_predikant', ''),
            mededelingen_url=data.get('mededelingen_url', ''),
            preek_am_url=data.get('preek_am_url', ''),
            ole_location=data.get('ole_location', ''),
            ole_predikant=data.get('ole_predikant', ''),
            youtube_link=data.get('youtube_link', ''),
            preek_ole_url=data.get('preek_ole_url', ''),
        )
        result = generator.create_campaign(
            name=name or f"PM {selected_date.strftime('%d-%m-%Y')}",
            subject=subject or f"GKIN Amstelveen {date_str}: Preek & mededelingen",
            html_content=html_content,
            scheduled_at=scheduled_at,
            list_ids=list_ids if list_ids else None,
        )
        if 'error' in result:
            error_msg = result['error']
            if result.get('details'):
                import json as _json
                error_msg += f" - Details: {_json.dumps(result['details'])}"
            return jsonify({'success': False, 'error': error_msg}), 500
        return jsonify({
            'success': True,
            'campaign_id': result.get('data', {}).get('id', 'unknown'),
            'name': name,
            'subject': subject,
            'scheduled': result.get('scheduled', False),
            'schedule_time': result.get('schedule_time', ''),
            'schedule_error': result.get('schedule_error', ''),
        })
    except Exception as e:
        import traceback; traceback.print_exc()
        return jsonify({'error': str(e)}), 500


# =============================================================================
# Health Check
# =============================================================================

def _read_doc_paragraphs(file_bytes, filename=''):
    """Extract paragraph texts from .doc or .docx bytes. Returns list of strings.
    Strips any existing translation section so only the source language is returned."""
    import io, re
    from docx import Document as DocxDocument

    # Markers that indicate an existing translation section starts here
    TRANSLATION_MARKERS = [
        'terjemahan ke dalam bahasa indonesia',
        'terjemahan ke dalam bahasa belanda',
        'terjemahan ke dalam bahasa',
        'vertaling naar het indonesisch',
        'vertaling naar het nederlands',
        'indonesian translation',
        'dutch translation',
    ]

    def _trim_to_source(paragraphs):
        """Remove everything from the first translation-marker paragraph onwards."""
        for i, text in enumerate(paragraphs):
            clean = text.strip().lower().lstrip('*_ ')
            if any(marker in clean for marker in TRANSLATION_MARKERS):
                return paragraphs[:i]
        return paragraphs

    ext = (filename or '').lower().rsplit('.', 1)[-1]
    try:
        doc = DocxDocument(io.BytesIO(file_bytes))
        all_paras = [p.text for p in doc.paragraphs]
        return _trim_to_source(all_paras), doc
    except Exception:
        if ext == 'doc':
            text = file_bytes.decode('latin-1', errors='ignore')
            runs = re.findall(r'[\x20-\x7e\x80-\xff]{4,}', text)
            paragraphs = [r.strip() for r in runs if r.strip()]
            return _trim_to_source(paragraphs), None
        raise


def _extract_images_from_run(run, doc):
    """Return a list of image byte blobs found in a docx run."""
    images = []
    ns = {
        'w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
        'a': 'http://schemas.openxmlformats.org/drawingml/2006/main',
        'v': 'urn:schemas-microsoft-com:vml',
        'r': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
    }
    for drawing in run._r.findall('.//w:drawing', ns):
        blip = drawing.find('.//a:blip', ns)
        if blip is not None:
            rId = blip.get('{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed')
            if rId:
                try:
                    rel = doc.part.rels[rId]
                    images.append(rel.target_part.blob)
                except Exception:
                    pass
    for pict in run._r.findall('.//w:pict', ns):
        im = pict.find('.//v:imagedata', ns)
        if im is not None:
            rId = im.get('{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id')
            if rId:
                try:
                    rel = doc.part.rels[rId]
                    images.append(rel.target_part.blob)
                except Exception:
                    pass
    return images


def _extract_preek_blocks(file_bytes):
    """Extract a list of text/image blocks from a .docx preek file.
    Strips any existing translation section when a translation marker is found."""
    import io
    from docx import Document
    from docx.oxml.text.paragraph import CT_P

    doc = Document(io.BytesIO(file_bytes))
    blocks = []
    markers = [
        'terjemahan ke dalam bahasa indonesia',
        'terjemahan ke dalam bahasa belanda',
        'terjemahan ke dalam bahasa',
        'vertaling naar het indonesisch',
        'vertaling naar het nederlands',
        'indonesian translation',
        'dutch translation',
    ]
    
    for p in doc.paragraphs:
        text = p.text.strip()
        if text:
            clean = text.lower().lstrip('*_ ')
            if any(m in clean for m in markers):
                break

        current_text = ''
        current_bold = any(r.bold for r in p.runs) if p.runs else False
        current_italic = any(r.italic for r in p.runs) if p.runs else False
        any_images = False
        
        # Check for images in this paragraph using multiple methods
        paragraph_images = []
        
        # Method 1: Check runs for inline images
        for run in p.runs:
            # Check if run has inline shapes (images)
            if hasattr(run._element, 'xpath'):
                # Try to find drawing elements
                for drawing in run._element.xpath('.//w:drawing'):
                    for blip in drawing.xpath('.//a:blip'):
                        rId = blip.get('{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed')
                        if rId:
                            try:
                                # Correct API: use doc.part.rels[rId]
                                rel = doc.part.rels[rId]
                                image_part = rel.target_part
                                paragraph_images.append(image_part.blob)
                                print(f"DEBUG: Found image via drawing/blip")
                            except Exception as e:
                                print(f"DEBUG: Error extracting image via drawing/blip: {e}")
                
                # Try to find pict elements (older format)
                for pict in run._element.xpath('.//w:pict'):
                    for imagedata in pict.xpath('.//v:imagedata'):
                        rId = imagedata.get('{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id')
                        if rId:
                            try:
                                rel = doc.part.rels[rId]
                                image_part = rel.target_part
                                paragraph_images.append(image_part.blob)
                                print(f"DEBUG: Found image via pict/imagedata")
                            except Exception as e:
                                print(f"DEBUG: Error extracting image via pict/imagedata: {e}")

        # Method 2: Check paragraph for inline shapes
        if hasattr(p, '_element'):
            for drawing in p._element.xpath('.//w:drawing'):
                for blip in drawing.xpath('.//a:blip'):
                    rId = blip.get('{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed')
                    if rId:
                        try:
                            rel = doc.part.rels[rId]
                            image_part = rel.target_part
                            if image_part.blob not in paragraph_images:
                                paragraph_images.append(image_part.blob)
                                print(f"DEBUG: Found image via paragraph drawing")
                        except Exception as e:
                            print(f"DEBUG: Error extracting image via paragraph: {e}")

        if paragraph_images:
            print(f"DEBUG: Found {len(paragraph_images)} image(s) in paragraph")
            if current_text:
                blocks.append({'type': 'text', 'text': current_text, 'bold': current_bold, 'italic': current_italic})
                current_text = ''
            blocks.append({'type': 'image', 'images': paragraph_images})
            any_images = True
        else:
            # Process text runs
            for run in p.runs:
                if run.text:
                    current_text += run.text
        
        if current_text or (not any_images and not p.runs):
            blocks.append({'type': 'text', 'text': current_text, 'bold': current_bold, 'italic': current_italic})
    
    print(f"DEBUG: Total blocks extracted: {len(blocks)}, text blocks: {sum(1 for b in blocks if b['type'] == 'text')}, image blocks: {sum(1 for b in blocks if b['type'] == 'image')}")
    return blocks


def _translate_text_blocks(client, text_blocks):
    """Translate a list of text blocks and return a list of translated strings.
    Uses [[BLOCK_N]] markers to keep translations aligned with the original.
    Image blocks are skipped in translation but their positions are preserved."""
    import re
    if not text_blocks:
        return []

    # Only translate text blocks, skip image blocks
    source_lines = []
    text_block_indices = []
    for i, b in enumerate(text_blocks):
        if b['type'] == 'text':
            source_lines.append(f'[[BLOCK_{len(text_block_indices)}]]')
            source_lines.append(b['text'])
            text_block_indices.append(i)
    
    if not source_lines:
        return []
    
    source_text = '\n'.join(source_lines)

    PROMPT = (
        "You are a professional church sermon translator.\n"
        "Your task: Determine the language of the text below, then translate it to the OTHER language.\n"
        "- If the text is in Indonesian (Bahasa Indonesia) → translate to Dutch (Nederlands).\n"
        "- If the text is in Dutch (Nederlands) → translate to Indonesian (Bahasa Indonesia).\n\n"
        "The text is divided into blocks marked with [[BLOCK_N]].\n"
        "Return the translation with the exact same [[BLOCK_N]] markers in the same order.\n"
        "Do NOT add, remove, rename, or translate the markers.\n"
        "Preserve the paragraph structure and line breaks within each block.\n"
        "Output ONLY the translated text with the markers.\n"
        "Use proper church and liturgical terminology in the target language.\n\n"
        "TEXT TO TRANSLATE:\n" + source_text
    )

    response = client.models.generate_content(model='gemini-2.5-flash', contents=PROMPT)
    translated = response.text.strip()

    pattern = re.compile(r'\[\[BLOCK_(\d+)\]\]\s*(.*?)(?=\[\[BLOCK_\d+\]\]|\Z)', re.DOTALL)
    matches = pattern.findall(translated)
    if matches:
        result = [''] * len(text_blocks)
        for idx_str, text in matches:
            idx = int(idx_str)
            if idx < len(text_block_indices):
                original_idx = text_block_indices[idx]
                result[original_idx] = text
        return result

    # Fallback: if the model ignored markers, split by lines and assign in order.
    parts = [p.strip() for p in translated.splitlines() if p.strip()]
    if len(parts) >= len(text_block_indices):
        result = [''] * len(text_blocks)
        for i, idx in enumerate(text_block_indices):
            if i < len(parts):
                result[idx] = parts[i]
        return result
    return parts + [''] * (len(text_block_indices) - len(parts))


def _build_bilingual_preek_docx(blocks, translated_texts):
    """Build a bilingual DOCX: one row per block, left = original, right = blue translation."""
    import io, os, tempfile, uuid
    from docx import Document
    from docx.shared import Cm, Pt, RGBColor
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement
    from docx.enum.table import WD_ALIGN_VERTICAL

    BLUE = RGBColor(0x21, 0x5E, 0x99)
    FONT = 'Aptos Display'

    doc = Document()
    table = doc.add_table(rows=0, cols=2)
    table.autofit = False
    # No table style, so we can control borders manually.

    def _set_borders(cell, left='nil', right='nil', top='nil', bottom='nil'):
        tcPr = cell._tc.get_or_add_tcPr()
        tcBorders = OxmlElement('w:tcBorders')
        for side, val in (('left', left), ('right', right), ('top', top), ('bottom', bottom)):
            border = OxmlElement(f'w:{side}')
            border.set(qn('w:val'), val)
            border.set(qn('w:sz'), '4')
            border.set(qn('w:space'), '0')
            border.set(qn('w:color'), '000000')
            tcBorders.append(border)
        tcPr.append(tcBorders)

    col_width = Cm(8.0)
    temp_image_paths = []

    for idx, b in enumerate(blocks):
        row = table.add_row()
        left_cell = row.cells[0]
        right_cell = row.cells[1]
        left_cell.width = col_width
        right_cell.width = col_width
        left_cell.vertical_alignment = WD_ALIGN_VERTICAL.TOP
        right_cell.vertical_alignment = WD_ALIGN_VERTICAL.TOP

        # Only a vertical separator between the two columns; no horizontal lines.
        _set_borders(left_cell, left='nil', right='single', top='nil', bottom='nil')
        _set_borders(right_cell, left='single', right='nil', top='nil', bottom='nil')

        if b['type'] == 'text':
            left_para = left_cell.paragraphs[0]
            left_run = left_para.add_run(b['text'])
            left_run.font.name = FONT
            if b.get('bold'):
                left_run.bold = True
            if b.get('italic'):
                left_run.italic = True

            right_para = right_cell.paragraphs[0]
            right_text = translated_texts[idx] if idx < len(translated_texts) else ''
            right_run = right_para.add_run(right_text)
            right_run.font.name = FONT
            right_run.font.color.rgb = BLUE
            if b.get('bold'):
                right_run.bold = True
            if b.get('italic'):
                right_run.italic = True

        elif b['type'] == 'image':
            for img_bytes in b['images']:
                try:
                    # Convert image to PNG using PIL to ensure compatibility
                    from PIL import Image
                    import io
                    
                    # Open image from bytes
                    img = Image.open(io.BytesIO(img_bytes))
                    
                    # Convert to PNG
                    png_bytes = io.BytesIO()
                    img.save(png_bytes, format='PNG')
                    png_bytes.seek(0)
                    
                    # Save to temp file
                    tmp_path = os.path.join(tempfile.gettempdir(), f'preek_img_{uuid.uuid4().hex}.png')
                    with open(tmp_path, 'wb') as f:
                        f.write(png_bytes.getvalue())
                    temp_image_paths.append(tmp_path)

                    left_para = left_cell.paragraphs[0]
                    left_run = left_para.add_run()
                    left_run.add_picture(tmp_path, width=Cm(7.3))

                    right_para = right_cell.paragraphs[0]
                    right_run = right_para.add_run()
                    right_run.add_picture(tmp_path, width=Cm(7.3))
                    
                    break  # Only add first image per block
                except Exception as e:
                    print(f"DEBUG: Error adding image to DOCX: {e}")
                    # Fallback: try original method without conversion
                    try:
                        if img_bytes[:2] == b'\xff\xd8':
                            ext = 'jpg'
                        elif img_bytes[:4] == b'\x89PNG':
                            ext = 'png'
                        else:
                            ext = 'png'
                        tmp_path = os.path.join(tempfile.gettempdir(), f'preek_img_{uuid.uuid4().hex}.{ext}')
                        with open(tmp_path, 'wb') as f:
                            f.write(img_bytes)
                        temp_image_paths.append(tmp_path)

                        left_para = left_cell.paragraphs[0]
                        left_run = left_para.add_run()
                        left_run.add_picture(tmp_path, width=Cm(7.3))

                        right_para = right_cell.paragraphs[0]
                        right_run = right_para.add_run()
                        right_run.add_picture(tmp_path, width=Cm(7.3))
                    except Exception as e2:
                        print(f"DEBUG: Fallback also failed: {e2}")

    out = io.BytesIO()
    doc.save(out)
    for p in temp_image_paths:
        try:
            os.remove(p)
        except Exception:
            pass
    out.seek(0)
    return out.getvalue()


def _detect_text_language_id_nl(text):
    """Quick heuristic to decide whether a preek is mostly Indonesian or Dutch."""
    words = re.findall(r'\w+', (text or '').lower())
    if not words:
        return 'N'
    NL_HINTS = {'de','het','een','en','van','voor','dat','die','in','te','met','op','zijn','als','door','over','naar','maar','om','uit','nog','dan','zal','kan','tot','wij','u','je','dit','deze','zullen','hebben','heeft','was','waren','ben','jij'}
    ID_HINTS = {'yang','dan','untuk','dengan','dari','pada','ini','itu','di','ke','akan','atau','juga','oleh','kita','kami','anda','saya','mereka','telah','sudah','sedang','dapat','bisa','adalah','sebagai','dalam','bagi','ada','tidak','bahwa','menjadi','saja','hanya','karena','sudahlah'}
    nl = sum(1 for w in words if w in NL_HINTS)
    id = sum(1 for w in words if w in ID_HINTS)
    return 'I' if id > nl else 'N'


def _date_from_main_liturgy_file(dbx, main_file=None):
    """Read the service date from a Main Liturgy file's Data!B3 cell."""
    from io import BytesIO
    from openpyxl import load_workbook
    try:
        main_path = _resolve_main_liturgy_path(dbx, main_file)
        _, resp = dbx.files_download(main_path)
        wb = load_workbook(BytesIO(resp.content), data_only=True)
        ws = wb['Data'] if 'Data' in wb.sheetnames else wb.active
        date_val = ws.cell(row=3, column=2).value
        if date_val:
            if isinstance(date_val, datetime):
                return date_val
            if isinstance(date_val, str):
                for fmt in ('%d-%m-%Y', '%Y-%m-%d'):
                    try:
                        return datetime.strptime(date_val, fmt)
                    except ValueError:
                        pass
    except Exception as e:
        print(f'[Preek date] Could not read Main Liturgy date: {e}')
    return None


def _preek_service_date(filename='', main_date=None):
    """Return a YYYYMMDD string for the preek date.
    Try the filename, then the selected Main Liturgy date, finally the
    upcoming Sunday."""
    m = re.search(r'(\d{4})(\d{2})(\d{2})', (filename or ''))
    if m:
        y, mo, d = int(m.group(1)), int(m.group(2)), int(m.group(3))
        if 2020 <= y <= 2050 and 1 <= mo <= 12 and 1 <= d <= 31:
            return f'{y}{mo:02d}{d:02d}'
    if main_date:
        return main_date.strftime('%Y%m%d')
    from datetime import timedelta
    now = datetime.now()
    days_to_sunday = (6 - now.weekday()) % 7
    sunday = now + timedelta(days=days_to_sunday)
    return sunday.strftime('%Y%m%d')



def _alternating_preek_pairs_from_texts(texts):
    """Detect a bilingual preek without columns: paragraphs alternate
    original / translation. Returns [(original, translation), ...]
    or None. First of each pair is the original (left column /
    notes), second the translation (right column / slides)."""
    paras = [t.strip() for t in texts if t and t.strip()]
    if len(paras) < 6:
        return None
    pairs = [(paras[i], paras[i + 1]) for i in range(0, len(paras) - 1, 2)]
    if len(paras) % 2:
        pairs.append((paras[-1], ''))

    def lang(text):
        words = re.findall(r'\w+', (text or '').lower())
        nl_hints = {'de','het','een','en','van','voor','dat','die','in','te','met','op',
                    'zijn','als','door','over','naar','maar','om','uit','nog','dan','zal',
                    'kan','tot','wij','u','je','dit','deze','zullen','hebben','heeft','was',
                    'waren','ben','jij'}
        id_hints = {'yang','dan','untuk','dengan','dari','pada','ini','itu','di','ke','akan',
                    'atau','juga','oleh','kita','kami','anda','saya','mereka','telah','sudah',
                    'sedang','dapat','bisa','adalah','sebagai','dalam','bagi','ada','tidak',
                    'bahwa','menjadi','saja','hanya','karena','sudahlah'}
        nl = sum(1 for w in words if w in nl_hints)
        idd = sum(1 for w in words if w in id_hints)
        return 'I' if idd > nl else 'N' if nl > idd else '?'

    decisive = alternating = 0
    directions = {}
    for left, right in pairs:
        ll, lr = lang(left), lang(right)
        if ll != '?' and lr != '?':
            decisive += 1
            if ll != lr:
                alternating += 1
                directions[(ll, lr)] = directions.get((ll, lr), 0) + 1
    if decisive < 3 or alternating < 0.8 * decisive:
        return None
    if directions and max(directions.values()) < 0.8 * alternating:
        return None
    return pairs


def _bilingual_preek_from_bytes(client, file_bytes, filename=''):
    """Extract, translate and build a bilingual Preek DOCX."""
    ext = (filename or '').lower().rsplit('.', 1)[-1]
    if ext == 'doc':
        paragraphs, _ = _read_doc_paragraphs(file_bytes, filename)
        blocks = [{'type': 'text', 'text': p, 'bold': False, 'italic': False} for p in paragraphs]
    else:
        blocks = _extract_preek_blocks(file_bytes)

    # Dominee-supplied bilingual version without columns: paragraphs
    # already alternate original / translation, so convert straight
    # to the standard 2-column layout without machine translation.
    if ext != 'doc':
        pairs = _alternating_preek_pairs_from_texts(
            [b['text'] for b in blocks if b['type'] == 'text'])
        if pairs:
            left_blocks = [{'type': 'text', 'text': left, 'bold': False, 'italic': False}
                           for left, _right in pairs]
            right_texts = [right for _left, right in pairs]
            docx_bytes = _build_bilingual_preek_docx(left_blocks, right_texts)
            source_lang = _detect_text_language_id_nl(
                ' '.join(left for left, _r in pairs)[:5000])
            target_lang = 'N' if source_lang == 'I' else 'I'
            return {'docx_bytes': docx_bytes, 'source_lang': source_lang,
                    'target_lang': target_lang}

    # Separate text blocks for translation, preserve image block positions
    text_block_indices = [i for i, b in enumerate(blocks) if b['type'] == 'text']
    text_blocks = [blocks[i] for i in text_block_indices]
    
    # Filter non-empty text blocks for translation
    non_empty_indices = [i for i, b in enumerate(text_blocks) if b['text'].strip()]
    non_empty_blocks = [text_blocks[i] for i in non_empty_indices]
    translated_non_empty = _translate_text_blocks(client, non_empty_blocks)
    
    # Build translated_texts array matching the full blocks length
    # Text blocks get translations, image blocks get empty strings
    translated_texts = [''] * len(blocks)
    
    # Map translated non-empty blocks back to their positions
    for pos, text_idx in enumerate(non_empty_indices):
        if pos < len(translated_non_empty):
            original_block_idx = text_block_indices[text_idx]
            translated_texts[original_block_idx] = translated_non_empty[pos]

    docx_bytes = _build_bilingual_preek_docx(blocks, translated_texts)
    source_sample = ' '.join(b['text'] for b in non_empty_blocks)[:5000]
    source_lang = _detect_text_language_id_nl(source_sample)
    target_lang = 'N' if source_lang == 'I' else 'I'
    return {'docx_bytes': docx_bytes, 'source_lang': source_lang, 'target_lang': target_lang}


@app.route('/liturgie/translate-preek', methods=['POST'])
def translate_preek():
    """Translate an uploaded DOCX preek file and return a bilingual DOCX."""
    import os, io

    api_key = os.environ.get('GEMINI_API_KEY', '')
    if not api_key:
        return jsonify({'error': 'Gemini API key niet geconfigureerd (GEMINI_API_KEY).'}), 500

    file = request.files.get('preek_file')
    if not file:
        return jsonify({'error': 'Geen bestand geüpload.'}), 400

    try:
        from google import genai
        client = genai.Client(api_key=api_key)

        file_bytes = file.read()
        result = _bilingual_preek_from_bytes(client, file_bytes, file.filename or '')

        out = io.BytesIO(result['docx_bytes'])
        return send_file(
            out,
            mimetype='application/vnd.openxmlformats-officedocument.wordprocessingml.document',
            as_attachment=True,
            download_name='Preek.docx'
        )

    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({'error': f'Vertaling mislukt: {str(e)}'}), 500


@app.route('/liturgie/translate-preek-inline', methods=['POST'])
def translate_preek_inline():
    """Translate an uploaded DOCX and return a base64 bilingual DOCX for liturgie generator."""
    import os, io, base64

    api_key = os.environ.get('GEMINI_API_KEY', '')
    if not api_key:
        return jsonify({'error': 'Gemini API key niet geconfigureerd (GEMINI_API_KEY).'}), 500

    file = request.files.get('preek_file')
    if not file:
        return jsonify({'error': 'Geen bestand geüpload.'}), 400

    try:
        from google import genai
        client = genai.Client(api_key=api_key)

        file_bytes = file.read()
        result = _bilingual_preek_from_bytes(client, file_bytes, file.filename or '')

        main_file = request.form.get('main_file')
        dbx = _get_dbx_liturgie()
        main_date = _date_from_main_liturgy_file(dbx, main_file) if main_file else None
        save_name = f"Preek {result['source_lang']}+{result['target_lang']} {_preek_service_date(file.filename or '', main_date)}.docx"
        save_path = f'{WORKING_FOLDER}/{save_name}'

        dbx.files_upload(
            result['docx_bytes'],
            save_path,
            mode=dropbox.files.WriteMode.overwrite
        )

        docx_b64 = base64.b64encode(result['docx_bytes']).decode('utf-8')

        return jsonify({
            'success': True,
            'translated_filename': save_name,
            'saved_to_dropbox': save_path,
            'docx_b64': docx_b64
        })

    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({'error': f'Vertaling mislukt: {str(e)}'}), 500


@app.route('/help')
def help_page():
    return render_template('help.html')


@app.route('/mededelingen-translate', methods=['POST'])
def translate_mededelingen():
    """Translate Dutch text to Indonesian for mededelingen."""
    import os

    api_key = os.environ.get('GEMINI_API_KEY', '')
    if not api_key:
        return jsonify({'error': 'Gemini API key niet geconfigureerd (GEMINI_API_KEY).'}), 500

    data = request.get_json() or {}
    text = data.get('text', '').strip()
    if not text:
        return jsonify({'error': 'Geen tekst om te vertalen.'}), 400

    try:
        from google import genai
        client = genai.Client(api_key=api_key)

        PROMPT = (
            "You are a professional church announcement translator.\n"
            "Your task: Translate the following Dutch (Nederlands) text to Indonesian (Bahasa Indonesia).\n"
            "Use proper church and liturgical terminology in Indonesian.\n"
            "Preserve the paragraph structure and line breaks.\n"
            "Output ONLY the translated text without any explanations.\n\n"
            "TEXT TO TRANSLATE:\n" + text
        )

        response = client.models.generate_content(model='gemini-2.5-flash', contents=PROMPT)
        translated = response.text.strip()

        return jsonify({'success': True, 'translated': translated})

    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({'error': f'Vertaling mislukt: {str(e)}'}), 500


@app.route('/health')
def health_check():
    # version = git SHA baked in at deploy time (see Dockerfile.fly /
    # deploy workflow), so a live-vs-GitHub drift is visible at a glance.
    return jsonify({
        'status': 'ok',
        'timestamp': datetime.now().isoformat(),
        'version': os.environ.get('GIT_SHA', 'unknown'),
        'storage_backend': os.environ.get('STORAGE_BACKEND', 'dropbox'),
    })


# =============================================================================
# Main Entry Point
# =============================================================================

if __name__ == '__main__':
    app.run(debug=True, port=5000)
