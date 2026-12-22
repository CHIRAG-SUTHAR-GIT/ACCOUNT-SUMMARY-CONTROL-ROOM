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
    form = {key: 'on' if value is True else str(value)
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
