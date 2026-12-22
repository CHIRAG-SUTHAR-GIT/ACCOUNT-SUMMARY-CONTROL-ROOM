"""Persistent administration settings for the web analyzer."""
import hmac
import json
import math
import os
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
}
FLOW_ENDPOINTS = {'get_flow_graph_roots', 'get_flow_graph_node', 'get_layer1_transactions',
                  'get_all_layer1_flows', 'get_all_transactions_tree', 'get_tree_data',
                  'get_flow_diagram', 'download_flow_diagram', 'get_transaction_details_flow'}
DEFAULTS = {
    'title': 'Transaction Tracker System',
    'subtitle': 'Gujarat Cyber Police - Fraud Transaction Analysis Tool',
    'max_files': 100, 'max_upload_mb': 50, 'recovery_amount': 500.0,
    'status_tolerance': 0.01, 'default_view': 'account', 'sound_enabled': True,
    'sound_volume': 40, 'replace_upload': True,
    **{key: True for key in FEATURES},
}


def setting(key):
    return g.get('cms_settings', DEFAULTS)[key] if has_request_context() else DEFAULTS[key]


def validate_settings(values):
    result = DEFAULTS.copy()
    for key, default in DEFAULTS.items():
        value = values.get(key, default)
        if isinstance(default, bool):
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
                      'sound_volume': (0, 100)}
            if isinstance(value, bool):
                raise ValueError(f'Invalid {key}')
            value = int(value) if isinstance(default, int) else float(value)
            lo, hi = limits[key]
            if not math.isfinite(value) or not lo <= value <= hi:
                raise ValueError(f'{key} must be between {lo} and {hi}')
        result[key] = value
    return result


def register_cms(app, rebuild, health):
    app.config['CMS_SETTINGS_PATH'] = os.environ.get(
        'CMS_SETTINGS_PATH', str(Path(app.instance_path) / 'analyzer-settings.json')
    )
    lock = RLock()
    app.secret_key = os.environ.get('CMS_SECRET_KEY') or secrets.token_hex(32)
    app.config.update(SESSION_COOKIE_HTTPONLY=True, SESSION_COOKIE_SAMESITE='Lax',
                      SESSION_COOKIE_SECURE=bool(os.environ.get('RENDER')))
    active_recovery = DEFAULTS['recovery_amount']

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
        nonlocal active_recovery
        lock.acquire()
        g.cms_locked = True
        g.cms_settings = load()
        app.config['MAX_CONTENT_LENGTH'] = setting('max_upload_mb') * 1024 * 1024
        if active_recovery != setting('recovery_amount'):
            rebuild()
            active_recovery = setting('recovery_amount')
        disabled = {endpoint for key, (_, endpoint) in FEATURES.items() if not setting(key)}
        if not setting('flow'):
            disabled.update(FLOW_ENDPOINTS)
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
                        key: request.form.get(key) == 'on' if isinstance(default, bool) else request.form.get(key, '')
                        for key, default in DEFAULTS.items()
                    })
                    save(values)
                    return redirect(url_for('cms_page', saved=1))
                except (ValueError, OSError) as exc:
                    error = f'Unable to save settings: {exc}'
            else:
                abort(400)
        return render_template('cms.html', authorized=authorized, configured=bool(password),
                               csrf=token(), error=error, saved=request.args.get('saved') == '1',
                               features=FEATURES, health=health() if authorized else {})
