from types import SimpleNamespace
from unittest.mock import Mock
import hashlib
import zipfile

import pytest

from server.app.excel_saved_review_format import read_saved_review_format
from server.app.excel_window_layout import ExcelWindowLayout, WindowInfo, WindowKey, WindowsExcelWindows, WindowLayoutError, path_hash
from server.app.models import ExcelSavedReviewFormatRequest, ExcelSavedReviewFormat

NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'


def fixture(tmp_path):
    path = tmp_path / 'saved.xlsx'
    with zipfile.ZipFile(path, 'w') as z:
        z.writestr('xl/workbook.xml', f'<workbook xmlns="{NS}" xmlns:r="{REL}"><sheets><sheet name="Authorized" sheetId="1" r:id="r1"/><sheet name="Forbidden" sheetId="2" r:id="r2"/></sheets></workbook>')
        z.writestr('xl/_rels/workbook.xml.rels', '<Relationships><Relationship Id="r1" Target="worksheets/sheet1.xml"/><Relationship Id="r2" Target="worksheets/sheet2.xml"/></Relationships>')
        z.writestr('xl/styles.xml', f'<styleSheet xmlns="{NS}"><fills><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FFFFFFFF"/></patternFill></fill></fills><cellXfs><xf fillId="0"/><xf fillId="1"/></cellXfs></styleSheet>')
        z.writestr('xl/worksheets/sheet1.xml', f'<worksheet xmlns="{NS}"><sheetFormatPr defaultRowHeight="13.5"/><sheetData><row r="1" ht="17.65"><c r="A1"><v>PRIVATE</v></c><c r="B1" s="1"/></row><row r="2" ht="24" customHeight="1"/></sheetData></worksheet>')
        z.writestr('xl/worksheets/sheet2.xml', 'FORBIDDEN_PRIVATE_SENTINEL')
    return path


def test_exact_automatic_height_and_fill_without_other_sheet_or_values(tmp_path, monkeypatch):
    path=fixture(tmp_path); reads=[]; original=zipfile.ZipFile.read
    def read(z,name,*args,**kwargs):
        reads.append(name);return original(z,name,*args,**kwargs)
    monkeypatch.setattr(zipfile.ZipFile,'read',read)
    result=read_saved_review_format(str(path),'Authorized',1,1,2,2)
    assert result['rows']==[{'height':17.65,'customHeight':False,'hidden':False},{'height':24,'customHeight':True,'hidden':False}]
    assert result['fills'][0]==[{'pattern':'None'},{'pattern':'Solid'}]
    assert 'PRIVATE' not in str(result)
    assert reads==['xl/workbook.xml','xl/_rels/workbook.xml.rels','xl/worksheets/sheet1.xml','xl/styles.xml']
    ExcelSavedReviewFormat.model_validate(result)


@pytest.mark.parametrize('args',[(1,1,20000,2),(1048576,1,2,1),(1,16384,1,2),(0,1,1,1)])
def test_limits_before_reading_file(args):
    with pytest.raises(ValueError): read_saved_review_format('missing.xlsx','Authorized',*args)


def native_fixture(tmp_path, saved=True):
    path=fixture(tmp_path);key=WindowKey(10,100)
    digest=hashlib.sha256(b'Authorized').hexdigest()
    request=ExcelSavedReviewFormatRequest(workbookPathHash=path_hash(str(path)),worksheetNameHash=digest,startRow=1,startColumn=1,rowCount=2,columnCount=2)
    info=WindowInfo(key,request.workbookPathHash,digest,'Authorized',False)
    native=WindowsExcelWindows.__new__(WindowsExcelWindows)
    native.gui=SimpleNamespace(EnumChildWindows=lambda h,fn,x:fn(11,x),GetClassName=lambda h:'EXCEL7')
    native.com=SimpleNamespace(CoInitialize=Mock(),CoUninitialize=Mock())
    native.describe=Mock(return_value=info);native.keys=lambda:[key]
    sheets=SimpleNamespace(Count=1,Item=lambda i:SimpleNamespace(Name='Authorized'))
    book=SimpleNamespace(Saved=saved,FullName=str(path),Worksheets=sheets)
    native._document_workbook=Mock(return_value=book)
    return native,info,request,book


def test_native_saved_owner_is_read_only_and_no_client_path(tmp_path):
    native,info,request,book=native_fixture(tmp_path)
    before=vars(book).copy()
    result=ExcelWindowLayout(native).saved_review_format(request)
    assert result['rows'][0]['height']==17.65
    assert vars(book)==before
    native.com.CoUninitialize.assert_called_once()


def test_native_dirty_file_is_not_current_format_evidence(tmp_path):
    native,info,request,book=native_fixture(tmp_path,False)
    with pytest.raises(WindowLayoutError) as error: native.saved_review_format(info,request)
    assert error.value.code=='FORMAT_SOURCE_NOT_SAVED'


def test_native_edit_during_saved_format_read_cannot_become_baseline(tmp_path,monkeypatch):
    native,info,request,book=native_fixture(tmp_path)
    def edit(*args):
        book.Saved=False
        return {'version':1,'rows':[],'fills':[]}
    monkeypatch.setattr('server.app.excel_saved_review_format.read_saved_review_format',edit)
    with pytest.raises(WindowLayoutError) as error: native.saved_review_format(info,request)
    assert error.value.code=='FORMAT_SOURCE_CHANGED'


def test_native_changed_or_ambiguous_owner_rejected(tmp_path):
    native,info,request,book=native_fixture(tmp_path)
    native.keys=lambda:[info.key,WindowKey(20,100)]
    with pytest.raises(WindowLayoutError): ExcelWindowLayout(native).saved_review_format(request)
    native.describe.return_value=None
    with pytest.raises(WindowLayoutError): native.saved_review_format(info,request)


def test_api_contract_origin_no_paths_no_values(monkeypatch):
    from test_excel_window_layout import client
    import server.app.main as main
    request={'workbookPathHash':'a'*64,'worksheetNameHash':'b'*64,'startRow':1,'startColumn':1,'rowCount':1,'columnCount':1}
    result={'version':1,'rows':[{'height':17.65,'customHeight':False,'hidden':False}],'fills':[[{'pattern':'None'}]]}
    mocked=Mock(return_value=result);monkeypatch.setattr(main.excel_window_layout,'saved_review_format',mocked)
    assert client().post('/api/office/review-layout/source-format',json=request).json()==result
    for extra in ('path','values','plan','hwnd'):
        assert client().post('/api/office/review-layout/source-format',json={**request,extra:'PRIVATE'}).status_code==422
    assert client(origin='http://localhost:3987').post('/api/office/review-layout/source-format',json=request).status_code==403
    assert mocked.call_count==1


def test_live_route_reuses_metadata_contract_and_origin_check(monkeypatch):
    from test_excel_window_layout import client
    import server.app.main as main
    request = {'workbookPathHash':'a'*64, 'worksheetNameHash':'b'*64,
               'startRow':1, 'startColumn':1, 'rowCount':1, 'columnCount':1}
    response = {'version':1,'rows':[{'height':13.5,'customHeight':False,'hidden':False}],
                'fills':[[{'pattern':'None'}]]}
    mocked = Mock(return_value=response)
    monkeypatch.setattr(main.excel_window_layout, 'saved_review_format', mocked)
    url = '/api/office/review-layout/live-format'
    assert client().post(url, json=request).json() == response
    assert client().post(url, json={**request, 'values':[[123]]}).status_code == 422
    assert client(origin='http://localhost:3987').post(url, json=request).status_code == 403
    mocked.assert_called_once_with(ExcelSavedReviewFormatRequest.model_validate(request), live=True)


def test_api_failure_retains_safe_stage_code_and_correlation_without_exception_text(monkeypatch, caplog):
    from test_excel_window_layout import client
    import server.app.main as main
    failure=WindowLayoutError('FORMAT_SOURCE_NOT_SAVED')
    failure.stage='saved-state-before'
    failure.__cause__=OSError(5,'PRIVATE E:/customer.xlsx')
    monkeypatch.setattr(main.excel_window_layout,'saved_review_format',Mock(side_effect=failure))
    request={'workbookPathHash':'a'*64,'worksheetNameHash':'b'*64,'startRow':1,'startColumn':1,'rowCount':1,'columnCount':1}
    with caplog.at_level('WARNING'):
        response=client().post('/api/office/review-layout/source-format',json=request)
    assert response.status_code==409
    detail=response.json()['detail']
    assert detail['code']=='FORMAT_SOURCE_NOT_SAVED'
    assert detail['diagnostic']['stage']=='saved-state-before'
    assert detail['diagnostic']['exceptionType']=='OSError'
    assert detail['diagnostic']['errorCode']==5
    assert len(detail['diagnostic']['requestId'])==36
    assert detail['diagnostic']['requestId'] in caplog.text
    assert 'PRIVATE' not in str(response.json())+caplog.text
    assert 'customer.xlsx' not in str(response.json())+caplog.text


def test_binding_failure_does_not_misreport_unsaved_workbook(tmp_path):
    native,info,request,book=native_fixture(tmp_path)
    native._document_workbook.return_value=None
    with pytest.raises(WindowLayoutError) as failure: native.saved_review_format(info,request)
    assert failure.value.code=='FORMAT_DOCUMENT_UNAVAILABLE'
    assert failure.value.format_stage=='document-binding'


@pytest.mark.parametrize('kind,expected_stage,expected_code',[
    ('dirty','saved-state-before','FORMAT_SOURCE_NOT_SAVED'),
    ('path','document-binding','FORMAT_WORKBOOK_CHANGED'),
    ('sheet','worksheet-binding','FORMAT_SHEET_AMBIGUOUS'),
    ('owner','owner-selection','FORMAT_WORKBOOK_AMBIGUOUS'),
    ('read','saved-file-read','FORMAT_UNAVAILABLE'),
])
def test_each_refusal_has_first_stage_and_no_write(tmp_path,monkeypatch,kind,expected_stage,expected_code):
    from server.app.excel_review_format_diagnostic import safe_format_diagnostic
    native,info,request,book=native_fixture(tmp_path)
    if kind=='dirty': book.Saved=False
    if kind=='path': book.FullName='other.xlsx'
    if kind=='sheet': request=request.model_copy(update={'worksheetNameHash':'0'*64})
    if kind=='owner': native.keys=lambda:[]
    if kind=='read': monkeypatch.setattr('server.app.excel_saved_review_format.read_saved_review_format',Mock(side_effect=OSError(5,'PRIVATE')))
    before=vars(book).copy()
    with pytest.raises(Exception) as failure: ExcelWindowLayout(native).saved_review_format(request)
    code=failure.value.code if isinstance(failure.value,WindowLayoutError) else 'FORMAT_UNAVAILABLE'
    assert code==expected_code
    diagnostic=safe_format_diagnostic(failure.value,'12345678-1234-1234-1234-123456789abc')
    assert diagnostic.stage==expected_stage
    assert 'PRIVATE' not in diagnostic.model_dump_json()
    assert vars(book)==before  # adapter did not Save, Activate, or set a workbook member


def test_hresult_diagnostic_never_serializes_com_args():
    from server.app.excel_review_format_diagnostic import safe_format_diagnostic
    class ComFailure(Exception):
        hresult=-2147418111
    failure=ComFailure('PRIVATE customer formula/path')
    result=safe_format_diagnostic(failure,'12345678-1234-1234-1234-123456789abc')
    assert result.hresult==-2147418111
    assert 'PRIVATE' not in result.model_dump_json()


def test_format_document_binding_requests_exception_preservation(tmp_path):
    native,info,request,book=native_fixture(tmp_path)
    native.saved_review_format(info,request)
    native._document_workbook.assert_called_once_with(11,info.key,raise_errors=True)


def test_document_workbook_only_diagnostic_path_propagates_bridge_exceptions():
    native=WindowsExcelWindows.__new__(WindowsExcelWindows)
    def document(child,visit,*,raise_errors=False):
        if raise_errors: raise OSError(5,'PRIVATE')
        return None
    native._document_window=document
    assert native._document_workbook(11,WindowKey(10,100)) is None
    with pytest.raises(OSError): native._document_workbook(11,WindowKey(10,100),raise_errors=True)
