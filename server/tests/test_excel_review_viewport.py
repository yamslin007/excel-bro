"""Viewport proof is independent of selected-cell proof and never writes cell content."""
from types import SimpleNamespace
from unittest.mock import Mock
import pytest
from pydantic import ValidationError
from server.app.excel_window_layout import WindowsExcelWindows, WindowInfo, WindowKey, WindowLayoutError
from server.app.models import ExcelReviewViewport


@pytest.mark.parametrize('focus,origin', [((2,2),(1,1)),((40,13),(37,11))])
@pytest.mark.parametrize('variant', ['ok','ignored-scroll','wrong-visible','replaced','split','saved-copy','edge-only'])
def test_final_viewport_is_observed_after_selection_and_activation(focus, origin, variant):
    actions=[]
    class Window:
        def __init__(self, hwnd):
            self.Hwnd=hwnd; self.Zoom=100; self.ScrollRow=2; self.ScrollColumn=2
            self.SplitRow=1 if variant=='split' else 0; self.SplitColumn=0
            self.ActiveSheet=SimpleNamespace(Cells=SimpleNamespace(Item=self.cell))
        def cell(self,row,column):
            def select():
                actions.append(('select',self.Hwnd,row,column))
                # Selection really scrolls to the changed cell in this substitute.
                self.ScrollRow,self.ScrollColumn=row,column
            return SimpleNamespace(Select=select)
        def Activate(self): actions.append(('activate',self.Hwnd))
        @property
        def VisibleRange(self):
            row,column=self.ScrollRow,self.ScrollColumn
            if variant=='ignored-scroll': row,column=focus
            if variant=='wrong-visible': row+=1
            return SimpleNamespace(Row=row,Column=column,Rows=SimpleNamespace(Count=20),Columns=SimpleNamespace(Count=focus[1]-column+1 if variant=='edge-only' else 8))
    original,copy=Window(10),Window(20)
    collection=SimpleNamespace(SyncScrollingSideBySide=True, Count=2,
        Item=lambda i: (original,copy)[i-1])
    original.Application=SimpleNamespace(Windows=collection)
    source=WindowInfo(WindowKey(10,1),'book','sheet','结果3',False)
    before=WindowInfo(WindowKey(20,1),'','sheet','结果3',variant!='saved-copy','EB_'+'a'*20)
    backend=WindowsExcelWindows.__new__(WindowsExcelWindows)
    backend._is_excel=lambda hwnd:{10:source.key,20:before.key}[hwnd]
    backend._window_metadata=lambda window,key:None if variant=='replaced' else {10:source,20:before}[window.Hwnd]
    view=ExcelReviewViewport(focusRow=focus[0],focusColumn=focus[1],topRow=origin[0],leftColumn=origin[1])
    if variant!='ok':
        with pytest.raises(WindowLayoutError) as failure:
            backend._align_verified_viewports(original,copy,source,before,view)
        assert failure.value.layout_stage == (
            'viewport-topology' if variant == 'split' else
            'viewport-identity' if variant in ('replaced', 'saved-copy') else 'viewport-readback')
    else:
        result=backend._align_verified_viewports(original,copy,source,before,view)
        assert result['original']==result['copy']==dict(topRow=origin[0],leftColumn=origin[1],bottomRow=origin[0]+19,rightColumn=origin[1]+7)
        assert actions==[('activate',20),('select',20,*focus),('activate',10),('select',10,*focus)]
        assert (original.ScrollRow,copy.ScrollRow)==(origin[0],origin[0])
        assert collection.SyncScrollingSideBySide is True


@pytest.mark.parametrize('field,value', [('topRow',0),('leftColumn',20000),('focusRow',True),('focusRow','2'),('topRow',3)])
def test_viewport_contract_rejects_ambiguous_metadata(field,value):
    with pytest.raises(ValidationError):
        ExcelReviewViewport(**{**dict(focusRow=2,focusColumn=2,topRow=1,leftColumn=1),field:value})


def test_current_bridge_runs_alignment_only_after_owned_sheet_selection():
    from server.tests.test_excel_window_layout import setup, REQUEST, SOURCE, COPY, NONCE, HASH
    service,native,_=setup()
    native.windows[COPY]=WindowInfo(COPY,'',HASH,'Ledger',True,NONCE)
    native.align_pair_viewport=Mock(return_value={'original':{},'copy':{}})
    request=REQUEST.model_copy(update={'copyIdentityVersion':2,'viewport':ExcelReviewViewport(focusRow=2,focusColumn=2,topRow=1,leftColumn=1)})
    service.select_copy_sheet(request)
    native.align_pair_viewport.assert_called_once_with(native.windows[SOURCE],native.windows[COPY],request.viewport)


@pytest.mark.parametrize("condition", ["reflow", "already-fit", "ambiguous", "wrong-stage", "still-clipped"])
def test_visible_fallback_reflows_only_for_one_owned_viewport_readback_failure(condition):
    from server.app.excel_window_layout import ExcelWindowLayout
    from server.tests.test_excel_window_layout import REQUEST, SOURCE, COPY, NONCE, HASH

    original = WindowInfo(SOURCE, REQUEST.workbookPathHash, HASH, "Ledger", False)
    before = WindowInfo(COPY, "", HASH, "Ledger", True, NONCE)
    native = WindowsExcelWindows.__new__(WindowsExcelWindows)
    native.keys = lambda: (SOURCE, COPY)
    native.describe = {SOURCE: original, COPY: before}.get
    native.select_pair_sheet = Mock()
    native.position_pair = Mock()
    receipt = {"original": {}, "copy": {}}
    refusal = WindowLayoutError("LAYOUT_VIEWPORT_UNVERIFIED" if condition != "ambiguous" else "LAYOUT_WINDOW_CHANGED")
    refusal.layout_stage = "viewport-binding" if condition == "wrong-stage" else "viewport-readback"
    native.align_pair_viewport = Mock(side_effect=(
        [receipt] if condition == "already-fit" else [refusal, refusal if condition == "still-clipped" else receipt]))
    viewport = ExcelReviewViewport(focusRow=9, focusColumn=1, topRow=6, leftColumn=1, occupiedPaneWidthCssPx=320)
    request = REQUEST.model_copy(update={"copyIdentityVersion": 2, "viewport": viewport})

    service = ExcelWindowLayout(native)
    if condition in ("reflow", "already-fit"):
        assert service.select_copy_sheet(request)["viewport"] == receipt
    else:
        with pytest.raises(WindowLayoutError) as failure:
            service.select_copy_sheet(request)
        assert failure.value is refusal
    if condition in ("reflow", "still-clipped"):
        native.position_pair.assert_called_once_with(SOURCE, COPY, original, before, occupied_pane_width=320)
        assert native.align_pair_viewport.call_count == 2
    else:
        native.position_pair.assert_not_called()
        assert native.align_pair_viewport.call_count == 1
