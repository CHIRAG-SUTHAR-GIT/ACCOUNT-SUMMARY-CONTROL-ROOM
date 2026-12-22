"""Persistent administration settings for the web analyzer."""
import hmac
import json
import math
import os
import re
import secrets
import tempfile
from pathlib import Path
from threading import RLock

from flask import abort, g, has_request_context, jsonify, redirect, render_template, request, session, url_for

FEATURES = {
    'upload': ('Upload workbooks', 'upload_file'),
    'clear': ('Clear loaded data', 'clear_data'),
    'report': ('Detailed Excel report', 'download_report'),
    'leaf': ('Leaf node report', 'download_leaf_nodes'),
    'partial': ('Partial status report', 'download_partial'),
    'account_summary': ('Account summary', 'download_account_summary'),
    'transaction_summary': ('Transaction ID summary', 'download_transaction_id_summary'),
    'excluded': ('Excluded records', 'get_excluded_records'),
    'flow': ('Flow diagrams', 'flow_diagram_page'),
    'account_view': ('Account transaction view', 'get_all_transactions'),
    'transaction_view': ('Transaction ID view', 'get_all_transactions_by_id'),
    'recovery_view': ('Recovery sheet totals and details', 'get_other_sheets_total'),
    'transaction_details': ('Transaction breakdown lookup', 'get_transaction_details'),
}
FLOW_ENDPOINTS = {'get_flow_graph_roots', 'get_flow_graph_node', 'get_layer1_transactions',
                  'get_all_layer1_flows', 'get_all_transactions_tree', 'get_tree_data',
                  'get_flow_diagram', 'download_flow_diagram', 'get_transaction_details_flow'}
FUNCTION_GROUPS = {endpoint: key for key, (_, endpoint) in FEATURES.items()}
FUNCTION_GROUPS.update({endpoint: 'flow' for endpoint in FLOW_ENDPOINTS})
FUNCTION_GROUPS.update({'get_sheet_details': 'recovery_view', 'get_transactions': 'account_view',
                        'get_transaction_details_flow': 'transaction_details'})

REPORT_PREFIXES = {
    'report': 'Account_Based_Report', 'leaf': 'Leaf_Nodes_Report',
    'partial': 'Partial_Status_Report', 'account_summary': 'Account_Summary_Report',
    'transaction_summary': 'Transaction_ID_Summary_Report', 'flow': 'Flow_Diagram',
}
MAIN_COLUMNS = ['Serial number', 'Acknowledgement number', 'Debited account',
                'Debited transaction ID', 'Bank name', 'Layer', 'Credited account',
                'IFSC', 'Transaction date', 'Credited transaction ID', 'Transaction amount',
                'Disputed amount', 'Reference number', 'Remarks', 'Action taken by', 'Action date']
DEFAULTS = {
    'title': 'Transaction Tracker System',
    'subtitle': 'Gujarat Cyber Police - Fraud Transaction Analysis Tool',
    'max_files': 100, 'max_upload_mb': 50, 'recovery_amount': 500.0,
    'status_tolerance': 0.01, 'default_view': 'account', 'sound_enabled': True,
    'sound_volume': 40, 'replace_upload': True, 'keyword_search': True,
    'bank_rules': [], 'excluded_credit_banks': ['OTHER', 'OTHERS'],
    'main_sheet_keywords': ['money transfer'], 'main_columns': list(range(1, 17)),
    'sheet_rules': [], 'report_prefixes': REPORT_PREFIXES.copy(),
    'flow_max_depth': 20,
    **{key: True for key in FEATURES},
}


def setting(key):
    return g.get('cms_settings', DEFAULTS)[key] if has_request_context() else DEFAULTS[key]


def key_text(value):
    return ' '.join(str(value).split()).casefold()


def bank_name(value):
    """Resolve configured exact bank aliases while retaining unregistered names."""
    name = str(value).strip()
    return bank_lookup().get(key_text(name), (name, ''))[0]


def bank_lookup():
    if has_request_context() and 'cms_bank_lookup' in g:
        return g.cms_bank_lookup
    result = {}
    for rule in setting('bank_rules'):
        for alias in [rule['name'], *rule['aliases']]:
            result[key_text(alias)] = (rule['name'], rule['group'])
    if has_request_context():
        g.cms_bank_lookup = result
    return result


def include_bank_in_pivots(value):
    if has_request_context() and 'cms_excluded_pivots' in g:
        excluded = g.cms_excluded_pivots
    else:
        excluded = {key_text(rule['name']) for rule in setting('bank_rules')
                    if not rule.get('include_in_pivots', True)}
        if has_request_context():
            g.cms_excluded_pivots = excluded
    return not any(key_text(bank_name(part)) in excluded for part in str(value).split(';'))


def bank_group(value):
    groups = []
    for part in str(value).split(';'):
        name, group = bank_lookup().get(key_text(part), (part.strip(), ''))
        groups.append(group or name)
    return '; '.join(dict.fromkeys(groups))


def sheet_rule(name):
    if has_request_context() and 'cms_sheet_lookup' in g:
        lookup = g.cms_sheet_lookup
    else:
        lookup = {key_text(alias): rule for rule in setting('sheet_rules')
                  for alias in [rule['name'], *rule['aliases']]}
        if has_request_context():
            g.cms_sheet_lookup = lookup
    return lookup.get(key_text(name))


def report_prefix(key):
    return setting('report_prefixes')[key]


def _text(value, label, allow_empty=False):
    if not isinstance(value, str) or len(value.strip()) > 160 or (not allow_empty and not value.strip()):
        raise ValueError(f'Invalid {label}')
    return value.strip()


def _names(value, label):
    if not isinstance(value, list) or len(value) > 1000:
        raise ValueError(f'Invalid {label}')
    return list(dict.fromkeys(_text(item, label) for item in value))


def _catalog(value, kind):
    if not isinstance(value, list) or len(value) > 1000:
        raise ValueError(f'Invalid {kind} catalog')
    used = set()
    result = []
    for item in value:
        if not isinstance(item, dict):
            raise ValueError(f'Invalid {kind} rule')
        name = _text(item.get('name'), f'{kind} name')
        if kind == 'sheet' and (len(name) > 31 or any(character in name for character in '[]:*?/\\')):
            raise ValueError(f'Invalid Excel sheet name: {name}')
        aliases = _names(item.get('aliases', []), f'{kind} alias')
        keys = {key_text(alias) for alias in [name, *aliases]}
        if used.intersection(keys):
            raise ValueError(f'Duplicate {kind} name or alias: {name}')
        used.update(keys)
        rule = {'name': name, 'aliases': aliases}
        if kind == 'bank':
            rule['group'] = _text(item.get('group', ''), 'bank group', True)
            include = item.get('include_in_pivots', True)
            if not isinstance(include, bool):
                raise ValueError('Invalid bank pivot inclusion')
            rule['include_in_pivots'] = include
        else:
            column = item.get('amount_column')
            if column in ('', None):
                column = None
            elif not isinstance(column, int) or isinstance(column, bool) or not 1 <= column <= 200:
                raise ValueError(f'Invalid recovery amount column for {name}')
            rule['amount_column'] = column
        result.append(rule)
    return result


def validate_settings(values):
    result = DEFAULTS.copy()
    for key, default in DEFAULTS.items():
        value = values.get(key, default)
        if key in ('bank_rules', 'sheet_rules'):
            value = _catalog(value, 'bank' if key == 'bank_rules' else 'sheet')
        elif key in ('excluded_credit_banks', 'main_sheet_keywords'):
            value = _names(value, key)
            if key == 'main_sheet_keywords' and not value:
                raise ValueError('Enter at least one main sheet keyword')
        elif key == 'main_columns':
            if not isinstance(value, list) or len(value) != len(MAIN_COLUMNS) or any(not isinstance(i, int) or isinstance(i, bool) or not 1 <= i <= 200 for i in value) or len(set(value)) != len(value):
                raise ValueError('Main column positions must be unique numbers from 1 to 200')
        elif key == 'report_prefixes':
            if not isinstance(value, dict):
                raise ValueError('Invalid report filenames')
            value = {name: value.get(name, prefix) for name, prefix in REPORT_PREFIXES.items()}
            if any(not isinstance(prefix, str) or not re.fullmatch(r'[A-Za-z0-9_-]{1,80}', prefix) for prefix in value.values()):
                raise ValueError('Report filename prefixes may contain letters, numbers, underscores and hyphens')
        elif isinstance(default, bool):
            if not isinstance(value, bool):
                raise ValueError(f'{key} must be true or false')
        elif key in ('title', 'subtitle'):
            if not isinstance(value, str) or not value.strip() or len(value) > 160:
                raise ValueError(f'{key} must contain 1–160 characters')
            value = value.strip()
        elif key == 'default_view':
            if value not in ('account', 'transaction'):
                raise ValueError('Invalid default view')
        else:
            limits = {'max_files': (1, 500), 'max_upload_mb': (1, 250),
                      'recovery_amount': (0, 1000000), 'status_tolerance': (0, 100),
                      'sound_volume': (0, 100), 'flow_max_depth': (1, 100)}
            if isinstance(value, bool):
                raise ValueError(f'Invalid {key}')
            value = int(value) if isinstance(default, int) else float(value)
            lo, hi = limits[key]
            if not math.isfinite(value) or not lo <= value <= hi:
                raise ValueError(f'{key} must be between {lo} and {hi}')
        result[key] = value
    if not result['account_view'] and not result['transaction_view']:
        raise ValueError('At least one transaction view must be enabled')
    if not result['account_view']:
        result['default_view'] = 'transaction'
    if not result['transaction_view']:
        result['default_view'] = 'account'
    return result


def register_cms(app, rebuild, health, observed_banks=lambda: []):
    app.config['CMS_SETTINGS_PATH'] = os.environ.get(
        'CMS_SETTINGS_PATH', str(Path(app.instance_path) / 'analyzer-settings.json')
    )
    lock = RLock()
    app.secret_key = os.environ.get('CMS_SECRET_KEY') or secrets.token_hex(32)
    app.config.update(SESSION_COOKIE_HTTPONLY=True, SESSION_COOKIE_SAMESITE='Lax',
                      SESSION_COOKIE_SECURE=bool(os.environ.get('RENDER')))
    map_settings = None

    def load():
        path = Path(app.config['CMS_SETTINGS_PATH'])
        if not path.exists():
            return DEFAULTS.copy()
        return validate_settings(json.loads(path.read_text(encoding='utf-8')))

    def save(values):
        path = Path(app.config['CMS_SETTINGS_PATH'])
        path.parent.mkdir(parents=True, exist_ok=True)
        with tempfile.NamedTemporaryFile(mode='w', encoding='utf-8', dir=path.parent, delete=False) as file:
            temp = Path(file.name)
            json.dump(values, file, indent=2)
        try:
            os.replace(temp, path)
        finally:
            temp.unlink(missing_ok=True)

    @app.before_request
    def configure_request():
        nonlocal map_settings
        lock.acquire()
        g.cms_locked = True
        g.cms_settings = load()
        app.config['MAX_CONTENT_LENGTH'] = setting('max_upload_mb') * 1024 * 1024
        current = (setting('recovery_amount'), setting('sheet_rules'))
        if map_settings != current:
            rebuild()
            map_settings = current
        disabled = {endpoint for key, (_, endpoint) in FEATURES.items() if not setting(key)}
        if not setting('flow'):
            disabled.update(FLOW_ENDPOINTS)
        if not setting('recovery_view'):
            disabled.add('get_sheet_details')
        if not setting('transaction_details'):
            disabled.add('get_transaction_details_flow')
        if not setting('account_view'):
            disabled.add('get_transactions')
        if request.endpoint in disabled:
            return jsonify(success=False, message='This feature is disabled in Settings.'), 403

    @app.teardown_request
    def release_lock(error):
        if g.pop('cms_locked', False):
            lock.release()

    @app.context_processor
    def cms_context():
        return {'cms': g.get('cms_settings', DEFAULTS)}

    @app.errorhandler(413)
    def too_large(error):
        return jsonify(success=False, message=f'Upload exceeds {setting("max_upload_mb")} MB.'), 413

    def token():
        return session.setdefault('cms_csrf', secrets.token_urlsafe(32))

    def verify_csrf():
        if not hmac.compare_digest(request.form.get('csrf', ''), token()):
            abort(403)

    @app.route('/cms', methods=['GET', 'POST'])
    def cms_page():
        password = os.environ.get('CMS_ADMIN_PASSWORD')
        authorized = bool(password and session.get('cms_admin') == hmac.digest(app.secret_key.encode(), password.encode(), 'sha256').hex())
        error = ''
        if request.method == 'POST':
            verify_csrf()
            action = request.form.get('action')
            if action == 'login' and password and hmac.compare_digest(request.form.get('password', '').encode(), password.encode()):
                session.clear()
                session['cms_admin'] = hmac.digest(app.secret_key.encode(), password.encode(), 'sha256').hex()
                return redirect(url_for('cms_page'))
            if action == 'login':
                error = 'Invalid password.'
            elif not authorized:
                abort(403)
            elif action == 'logout':
                session.clear()
                return redirect(url_for('cms_page'))
            elif action in ('save', 'reset'):
                try:
                    values = DEFAULTS.copy() if action == 'reset' else validate_settings({
                        key: (request.form.get(key) == 'on' if isinstance(default, bool) else
                              json.loads(request.form[key]) if isinstance(default, (list, dict)) and key in request.form else
                              default if key not in request.form else request.form[key])
                        for key, default in DEFAULTS.items()
                    })
                    save(values)
                    return redirect(url_for('cms_page', saved=1))
                except (ValueError, OSError) as exc:
                    error = f'Unable to save settings: {exc}'
            else:
                abort(400)
        functions = []
        if authorized:
            for route in sorted(app.url_map.iter_rules(), key=lambda route: route.rule):
                if route.endpoint == 'static':
                    continue
                group = FUNCTION_GROUPS.get(route.endpoint)
                functions.append({'path': route.rule, 'name': route.endpoint.replace('_', ' ').title(),
                                  'method': ', '.join(sorted(route.methods - {'HEAD', 'OPTIONS'})),
                                  'group': FEATURES[group][0] if group else 'Core application',
                                  'enabled': setting(group) if group else True})
        return render_template('cms.html', authorized=authorized, configured=bool(password),
                               csrf=token(), error=error, saved=request.args.get('saved') == '1',
                               features=FEATURES, functions=functions, main_columns=MAIN_COLUMNS, report_prefixes=REPORT_PREFIXES, health=health() if authorized else {}, observed_banks=observed_banks() if authorized else [])
