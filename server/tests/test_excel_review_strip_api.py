from fastapi import FastAPI
from fastapi.testclient import TestClient

import server.app.main as main
from server.app.excel_review_strip_api import create_review_strip_router
from server.app.excel_window_layout import ExcelWindowLayout
from server.tests.test_excel_review_strip import Native, REQUEST, ORIGIN


def client():
    app = FastAPI()
    app.include_router(create_review_strip_router(ExcelWindowLayout(Native()), main._review_layout_origin))
    return TestClient(app, client=('127.0.0.1', 50100), base_url='http://127.0.0.1')


def test_strict_origin_no_caller_paths_and_no_cross_origin_lease():
    with client() as c:
        path = '/api/office/review-strip/open'
        assert c.post(path, json=REQUEST.model_dump()).status_code == 403
        assert c.post(path, json=REQUEST.model_dump(), headers={'Origin': 'https://evil.invalid'}).status_code == 403
        assert c.post(path, json={**REQUEST.model_dump(), 'hwnd': 10}, headers={'Origin': ORIGIN}).status_code == 422
        opened = c.post(path, json=REQUEST.model_dump(), headers={'Origin': ORIGIN})
        assert opened.status_code == 200
        body = {'session': opened.json()['session']}
        assert c.post('/api/office/review-strip/state', json=body, headers={'Origin': 'https://127.0.0.1:3000'}).status_code == 409
        assert c.post('/api/office/review-strip/state', json=body, headers={'Origin': ORIGIN}).json()['state'] == 'ready'
        assert c.post('/api/office/review-strip/close', json=body, headers={'Origin': ORIGIN}).json()['state'] == 'closed'
        assert c.post('/api/office/review-strip/state', json=body, headers={'Origin': ORIGIN}).status_code == 409


def test_failure_log_has_only_fixed_action_and_code(monkeypatch, caplog):
    native = Native()
    def fail(*args):
        raise RuntimeError('private workbook path and cells must never enter logs')
    monkeypatch.setattr(native, 'review_strip', fail)
    app = FastAPI()
    app.include_router(create_review_strip_router(ExcelWindowLayout(native), main._review_layout_origin))
    with TestClient(app, client=('127.0.0.1', 50100), base_url='http://127.0.0.1') as c:
        response = c.post('/api/office/review-strip/open', json=REQUEST.model_dump(), headers={'Origin': ORIGIN})
    assert response.status_code == 409
    assert 'native_review_strip action=open code=STRIP_UNAVAILABLE' in caplog.text
    assert 'private workbook' not in caplog.text
