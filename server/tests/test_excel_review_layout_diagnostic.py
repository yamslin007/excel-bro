"""Layout failures retain bounded provenance, never host text or cell data."""
from server.app import main
from server.app.excel_window_layout import WindowLayoutError
from server.app.models import ExcelReviewViewport
from server.tests.test_excel_review_sheet_switch import prepared_pair
from server.tests.test_excel_window_layout import REQUEST, client
from types import SimpleNamespace
import pytest
from server.app.excel_window_layout import WindowsExcelWindows
from server.app.excel_review_layout_diagnostic import layout_stage, safe_layout_diagnostic


def test_suspend_failure_has_its_own_diagnostic(monkeypatch, caplog):
    def reject(*_):
        with layout_stage('suspend-link-check'):
            raise WindowLayoutError('LAYOUT_COMPARISON_AMBIGUOUS')
    monkeypatch.setattr(main.excel_window_layout, 'view_copy', reject)
    response = client().post('/api/office/review-layout/suspend', json=REQUEST.model_dump())
    detail = response.json()['detail']
    assert response.status_code == 409
    assert detail['code'] == 'LAYOUT_COMPARISON_AMBIGUOUS'
    assert detail['diagnostic']['stage'] == 'suspend-link-check'
    assert detail['diagnostic']['requestId'] in caplog.text


def test_select_failure_preserves_first_code_stage_and_safe_cause(monkeypatch, caplog):
    native, service = prepared_pair()
    class NativeFailure(Exception):
        hresult = -2147418111
        winerror = 5
    def fail(*_):
        try:
            raise NativeFailure('PRIVATE E:/customer.xlsx')
        except NativeFailure as exc:
            error = WindowLayoutError('LAYOUT_VIEWPORT_UNVERIFIED')
            error.layout_stage = 'viewport-readback'
            raise error from exc
    native.align_pair_viewport = fail
    monkeypatch.setattr(main, 'excel_window_layout', service)
    request = REQUEST.model_copy(update={'copyIdentityVersion': 2,
        'viewport': ExcelReviewViewport(focusRow=40, focusColumn=13, topRow=37, leftColumn=11)})
    response = client().post('/api/office/review-layout/select-sheet', json=request.model_dump())
    assert response.status_code == 409
    detail = response.json()['detail']
    assert detail['code'] == 'LAYOUT_VIEWPORT_UNVERIFIED'
    diagnostic = detail['diagnostic']
    assert diagnostic['stage'] == 'viewport-readback'
    assert diagnostic['exceptionType'] == 'NativeFailure'
    assert diagnostic['hresult'] == -2147418111
    assert diagnostic['errorCode'] == 5
    assert diagnostic['requestId'] in caplog.text
    assert 'PRIVATE' not in response.text + caplog.text
    assert native.moves == []
    assert native.close_posted == []


def test_native_document_callback_propagates_original_refusal_instead_of_none():
    bridge = WindowsExcelWindows.__new__(WindowsExcelWindows)
    flags = []
    error = WindowLayoutError('LAYOUT_VIEWPORT_SPLIT_UNSUPPORTED')
    def document(_child, callback, *, raise_errors=False):
        flags.append(raise_errors)
        try:
            return callback(SimpleNamespace())
        except Exception:
            if raise_errors:
                raise
            return None
    bridge._document_window = document
    def visit(_):
        with layout_stage('viewport-topology'):
            raise error
    with pytest.raises(WindowLayoutError) as failure:
        with layout_stage('original-document-binding'):
            bridge._layout_document_window(1, visit)
    assert failure.value is error
    assert failure.value.layout_stage == 'viewport-topology'
    assert flags == [True]


def test_missing_native_document_uses_layout_code_not_format_code():
    bridge = WindowsExcelWindows.__new__(WindowsExcelWindows)
    def document(*_, **__):
        raise WindowLayoutError('FORMAT_DOCUMENT_UNAVAILABLE')
    bridge._document_window = document
    with pytest.raises(WindowLayoutError) as failure:
        bridge._layout_document_window(1, lambda _: None)
    assert failure.value.code == 'LAYOUT_DOCUMENT_UNAVAILABLE'


def test_unknown_native_failure_keeps_metadata_but_does_not_reflect_text(monkeypatch):
    _, service = prepared_pair()
    def fail(_):
        raise OSError(5, 'PRIVATE')
    monkeypatch.setattr(service, 'select_copy_sheet', fail)
    monkeypatch.setattr(main, 'excel_window_layout', service)
    response = client().post('/api/office/review-layout/select-sheet',
        json=REQUEST.model_copy(update={'copyIdentityVersion':2}).model_dump())
    detail = response.json()['detail']
    assert detail['code'] == 'LAYOUT_SELECT_UNAVAILABLE'
    assert detail['diagnostic']['stage'] == 'unknown'
    assert detail['diagnostic']['errorCode'] == 5
    assert 'PRIVATE' not in response.text


def test_unsafe_exception_properties_are_not_serialized():
    class Unsafe(Exception):
        hresult = True
        errno = 2**40
        @property
        def winerror(self):
            raise ValueError('PRIVATE')
    exc = Unsafe('PRIVATE')
    exc.layout_stage = 'PRIVATE'
    result = safe_layout_diagnostic(exc, '12345678-1234-1234-1234-123456789abc').model_dump()
    assert result['stage'] == 'unknown'
    assert result['errorCode'] is None and result['hresult'] is None
    assert 'PRIVATE' not in str(result)
