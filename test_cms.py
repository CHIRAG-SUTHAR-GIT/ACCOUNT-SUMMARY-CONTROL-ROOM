"""Exercise the analyzer and CMS through the public Flask entry points."""
import io
import json
from pathlib import Path

import pytest
from openpyxl import Workbook, load_workbook

import app_account
from cms import DEFAULTS
from test_strict_deduplication import _main_row


@pytest.fixture
def client(tmp_path, monkeypatch):
    monkeypatch.setenv('CMS_ADMIN_PASSWORD', 'test-admin')
    monkeypatch.setitem(app_account.app.config, 'CMS_SETTINGS_PATH', str(tmp_path / 'settings.json'))
    monkeypatch.setitem(app_account.app.config, 'UPLOAD_FOLDER', str(tmp_path))
    with app_account.app.test_client() as client:
        client.post('/clear-data')
        yield client
        client.post('/clear-data')


def _csrf(client):
    with client.session_transaction() as session:
        return session['cms_csrf']


def _login(client):
    assert client.get('/cms').status_code == 200
    assert client.post('/cms', data={'action': 'login', 'csrf': _csrf(client),
                                     'password': 'test-admin'}).status_code == 302
    assert b'Current analysis' in client.get('/cms').data


def _save(client, **changes):
    form = {key: 'on' if value is True else json.dumps(value) if isinstance(value, (list, dict)) else str(value)
            for key, value in (DEFAULTS | changes).items() if value is not False}
    return client.post('/cms', data=form | {'action': 'save', 'csrf': _csrf(client)})


def _workbook():
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = 'Money Transfer'
    sheet.append([f'Column {i}' for i in range(17)])
    sheet.append(_main_row(serial=1))
    recovery = workbook.create_sheet('Others Less Than 500')
    recovery.append([f'Column {i}' for i in range(6)])
    recovery.append([1, 'ACK-001', '9876544321', 'CREDIT-001', 'Example Bank', 500])
    stream = io.BytesIO()
    workbook.save(stream)
    stream.seek(0)
    return stream


def test_cms_auth_settings_and_feature_controls(client):
    assert client.get('/cms').status_code == 200
    assert _save(client, title='Unauthorized').status_code == 403
    _login(client)
    assert _save(client, title='Custom Analyzer', max_files=1, leaf=False).status_code == 302
    assert b'Custom Analyzer</h1>' in client.get('/').data
    assert client.get('/download-leaf-nodes').status_code == 403
    assert _save(client, max_files=0).status_code == 200
    settings = json.loads(Path(app_account.app.config['CMS_SETTINGS_PATH']).read_text(encoding='utf-8'))
    assert settings['max_files'] == 1
    result = client.post('/upload', data={'file': [(_workbook(), 'one.xlsx'), (_workbook(), 'two.xlsx')]})
    assert not result.json['success']
    assert client.post('/cms', data={'action': 'reset', 'csrf': _csrf(client)}).status_code == 302
    assert b'Transaction Tracker System' in client.get('/').data


def test_upload_replacement_reports_and_flow(client):
    _login(client)
    assert _save(client, recovery_amount=250).status_code == 302
    assert client.post('/upload', data={'file': (_workbook(), 'first.xlsx')}).json['success']
    result = client.post('/upload', data={'file': [(io.BytesIO(b'invalid'), 'bad.xlsx'),
                                                  (_workbook(), 'second.xlsx')]})
    assert result.json['success']
    assert app_account.uploaded_files_count == 1
    assert len(app_account.df_main) == 1
    assert client.get('/api/other-sheets-total').status_code == 200
    with app_account.app.test_request_context('/'):
        app_account.app.preprocess_request()
        assert app_account.get_transaction_breakdown('CREDIT-001')[0]['amount'] == 250
    assert _save(client, recovery_amount=125).status_code == 302
    with app_account.app.test_request_context('/'):
        app_account.app.preprocess_request()
        assert app_account.get_transaction_breakdown('CREDIT-001')[0]['amount'] == 125
    for endpoint in ('download-report', 'download-leaf-nodes', 'download-partial',
                     'download-account-summary', 'download-transaction-id-summary'):
        response = client.get('/' + endpoint)
        assert response.status_code == 200
        assert load_workbook(io.BytesIO(response.data)).sheetnames
    for endpoint in ('api/all-transactions', 'api/all-transactions-by-id', 'api/flow-graph/roots',
                     'api/flow-graph/node/0', 'api/get_flow_diagram/DEBIT-001',
                     'api/get_tree_data/DEBIT-001', 'api/get_transaction_details/DEBIT-001'):
        response = client.get('/' + endpoint)
        assert response.status_code == 200
        assert not isinstance(response.json, dict) or 'error' not in response.json
    response = client.get('/download_flow_diagram/DEBIT-001')
    assert response.status_code == 200
    assert response.mimetype == 'text/html'
    assert b'flowData = {' in response.data


def test_bank_master_group_pivot_and_keyword_search(client):
    _login(client)
    rules = [{'name': 'Regional Rural Bank', 'aliases': ['Example Bank'], 'group': 'RRB'},
             {'name': 'New Bank', 'aliases': [], 'group': 'Commercial'}]
    assert _save(client, bank_rules=rules).status_code == 302
    assert client.post('/upload', data={'file': (_workbook(), 'banks.xlsx')}).json['success']
    accounts = client.get('/api/all-transactions?q=RRB').json
    assert accounts and any(row['bank_name'] == 'Regional Rural Bank' for row in accounts)
    assert client.get('/api/all-transactions?q=Example+Bank').json
    assert client.get('/api/all-transactions?q=missing-bank').json == []
    assert client.get('/api/all-transactions-by-id?q=RRB').json
    assert client.get('/api/flow-graph/roots?q=RRB').json['roots']
    response = client.get('/download-account-summary')
    book = load_workbook(io.BytesIO(response.data))
    assert 'Bank Group Summary' in book.sheetnames
    assert 'RRB' in [row[1] for row in book['Bank Group Summary'].iter_rows(min_row=2, values_only=True)]
    assert _save(client, bank_rules=[{'name': 'Other Name', 'aliases': ['Example Bank'], 'group':'RRB'}]).status_code == 302
    assert any(row['bank_name'] == 'Other Name' for row in client.get('/api/all-transactions').json)
    assert _save(client, bank_rules=[{'name': 'Regional Rural Bank', 'aliases': ['Example Bank'], 'group':'RRB', 'include_in_pivots': False}]).status_code == 302
    response = client.get('/download-account-summary')
    book = load_workbook(io.BytesIO(response.data))
    assert 'Regional Rural Bank' not in [row[1] for row in book['Bank Wise Summary'].iter_rows(min_row=2, values_only=True)]
    assert client.get('/api/all-transactions?q=RRB').json
    assert _save(client, bank_rules=[]).status_code == 302
    assert any(row['bank_name'] == 'Example Bank' for row in client.get('/api/all-transactions').json)


def test_sheet_rules_column_mapping_and_export_names(client):
    _login(client)
    rules = [{'name':'Transaction put on hold', 'aliases':['Custom Hold'], 'amount_column': 5}]
    prefixes = DEFAULTS['report_prefixes'] | {'account_summary': 'Custom_Pivot'}
    columns = DEFAULTS['main_columns'].copy()
    columns[2], columns[6] = columns[6], columns[2]
    assert _save(client, main_sheet_keywords=['custom transfer'], main_columns=columns, sheet_rules=rules, report_prefixes=prefixes).status_code == 302
    workbook = load_workbook(_workbook())
    main_sheet = workbook['Money Transfer']
    main_sheet.title = 'Custom Transfer'
    for row in main_sheet.iter_rows():
        row[2].value, row[6].value = row[6].value, row[2].value
    recovery = workbook['Others Less Than 500']
    recovery.title = 'Custom Hold'
    recovery.cell(2, 5, 123)
    stream = io.BytesIO()
    workbook.save(stream)
    stream.seek(0)
    assert client.post('/upload', data={'file': (stream, 'custom.xlsx')}).json['success']
    assert app_account.df_main.iloc[0, 2] == 'XXXXXX1234'
    result = client.get('/api/sheet-details/Transaction%20put%20on%20hold?q=CREDIT-001').json
    assert result['count'] == 1 and result['transactions'][0]['amount'] == 123
    response = client.get('/download-account-summary')
    assert 'Custom_Pivot_' in response.headers['Content-Disposition']
    assert _save(client, bank_rules=[{'name':'Bank A','aliases':['same'],'group':''},{'name':'Bank B','aliases':['same'],'group':''}]).status_code == 200


def test_historical_web_entrypoints_include_cms(client):
    import importlib
    for module_name in ('app', 'app_account', 'app_new', 'app_final', 'app_direct'):
        module = importlib.import_module(module_name)
        assert module.app is app_account.app
        response = module.app.test_client().get('/cms')
        assert response.status_code == 200
        assert b'Administrator sign in' in response.data
    health = client.get('/health')
    assert health.status_code == 200
    assert health.json['cms_available'] is True
