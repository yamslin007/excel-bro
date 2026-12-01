from fastapi import FastAPI
from fastapi.testclient import TestClient
import json
import pytest

import server.app.main as main
from server.app import excel_review_strip_api as strip_api
from server.app.excel_review_strip_api import create_review_strip_router
from server.app.excel_window_layout import ExcelWindowLayout, WindowLayoutError
from server.tests.test_excel_review_strip import Native, REQUEST, ORIGIN


@pytest.fixture(autouse=True)
def _isolated_failure_log(monkeypatch, tmp_path):
    """失败码会落一行本地日志：测试一律写到临时目录，不污染真实数据根。"""
    monkeypatch.setattr(strip_api, 'application_data_root', lambda: tmp_path)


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
    # 没归类的异常也要留下"是什么"：只有泛化码，下一次仍然只能猜是哪一层坏了。
    assert 'error=RuntimeError' in caplog.text
    assert 'private workbook' not in caplog.text


def test_failure_code_is_written_to_the_local_log_without_private_data(monkeypatch, tmp_path):
    """界面只显示一句「未能载入」，所以失败码必须落到磁盘上可复查。"""
    native = Native()

    def fail(*args):
        raise RuntimeError('private workbook path C:\\secret\\book.xlsx')

    monkeypatch.setattr(native, 'review_strip', fail)
    app = FastAPI()
    app.include_router(create_review_strip_router(ExcelWindowLayout(native), main._review_layout_origin))
    with TestClient(app, client=('127.0.0.1', 50100), base_url='http://127.0.0.1') as c:
        assert c.post('/api/office/review-strip/open', json=REQUEST.model_dump(),
                      headers={'Origin': ORIGIN}).status_code == 409
    lines = (tmp_path / 'logs' / 'native-review-strip.jsonl').read_text(encoding='utf-8').splitlines()
    assert [json.loads(line) for line in lines] == [
        {'utc': json.loads(lines[0])['utc'], 'action': 'open', 'code': 'STRIP_UNAVAILABLE',
         'detail': {'error': 'RuntimeError', 'hresult': None}}]
    assert 'secret' not in lines[0]


def test_stage_detail_reaches_the_local_log_but_never_the_response(monkeypatch, tmp_path):
    """折成 STRIP_COMPONENT_UNAVAILABLE 时，阶段细节只进本机日志。

    界面与响应保持原来那句；窗口坐标与句柄属于本机取证材料，不出本机。
    """
    native = Native()

    def fail(*args):
        raise WindowLayoutError('STRIP_COMPONENT_UNAVAILABLE', {
            'stage': 'call', 'code': 'STRIP_OWNER_CHANGED', 'error': 'com_error',
            'hresult': '-2147352567', 'rects': {'copy': (0, 0, 720, 900), 'original': (720, 0, 1440, 900)}})

    monkeypatch.setattr(native, 'review_strip', fail)
    app = FastAPI()
    app.include_router(create_review_strip_router(ExcelWindowLayout(native), main._review_layout_origin))
    with TestClient(app, client=('127.0.0.1', 50100), base_url='http://127.0.0.1') as c:
        response = c.post('/api/office/review-strip/open', json=REQUEST.model_dump(), headers={'Origin': ORIGIN})
    assert response.status_code == 409
    assert response.json()['detail'] == {
        'code': 'STRIP_COMPONENT_UNAVAILABLE', 'message': '原生对比条未就绪，已保留审阅面板和副本。', 'retryable': False}
    record = json.loads((tmp_path / 'logs' / 'native-review-strip.jsonl').read_text(encoding='utf-8').splitlines()[0])
    assert record['code'] == 'STRIP_COMPONENT_UNAVAILABLE'
    assert record['detail']['stage'] == 'call'
    assert record['detail']['code'] == 'STRIP_OWNER_CHANGED'
    assert record['detail']['rects']['original'] == [720, 0, 1440, 900]
