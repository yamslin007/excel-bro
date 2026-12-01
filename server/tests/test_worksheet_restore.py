"""原地撤销（restore）的自动化验收。

替身不是"再造一套模型"，而是把**真实的** `before.xlsx` 读回来：`SaveCopyAs` 用
openpyxl 写盘，`restore_session` 再用 openpyxl 打开它。这样被测的是
"归档里到底有什么"与"放回去之后目录/内容/可见性对不对"，而不是我们对归档的假设。

替身只模拟 COM 的形状：`Worksheets.Count/Item`、`Worksheet.Copy(Before, After)`、
`Worksheet.Cells(r, c).Formula`、`Workbook.Names`。删除时把幸存表里引用被删表的
公式改写成 `=#REF!...`，模拟真实宿主的行为 —— 这样"放回表之后 #REF! 不会自动复原"
这件事是被真的演出来的。
"""
from __future__ import annotations

import json
import os
import re
import time
from contextlib import contextmanager
from pathlib import Path

import pytest
from openpyxl import Workbook, load_workbook

from server.app.models import WorksheetDeleteCheckpointRequest
from server.app.worksheet_checkpoint import WorksheetCheckpointService


class CellModel:
    def __init__(self, formula=""):
        self._formula = formula

    @property
    def Formula(self):
        return self._formula

    @Formula.setter
    def Formula(self, value):
        self._formula = value


class Count:
    def __init__(self, value):
        self.Count = value


class UsedRange:
    def __init__(self, sheet):
        self._sheet = sheet
        self.Rows = Count(sheet.rows())
        self.Columns = Count(sheet.columns())
        self.Row = 1
        self.Column = 1

    @property
    def Formula(self):
        sheet = self._sheet
        return tuple(
            tuple(sheet.cell(row, column).Formula for column in range(1, sheet.columns() + 1))
            for row in range(1, sheet.rows() + 1)
        )


class SheetModel:
    def __init__(self, name, book, visible=-1, cells=None):
        self.Name = name
        self.Parent = book
        self.Visible = visible
        self._cells = dict(cells or {})
        self.fail_copy = False

    def rows(self):
        return max([row for row, _ in self._cells] + [1])

    def columns(self):
        return max([column for _, column in self._cells] + [1])

    def cell(self, row, column):
        key = (row, column)
        if key not in self._cells:
            self._cells[key] = CellModel("")
        return self._cells[key]

    @property
    def UsedRange(self):
        return UsedRange(self)

    def Cells(self, row, column):
        return self.cell(row, column)

    def Delete(self):
        self.Parent.sheets.remove(self)

    def Copy(self, Before=None, After=None):
        if self.fail_copy:
            raise RuntimeError("copy failed")
        anchor = After if After is not None else Before
        if anchor is None:
            raise RuntimeError("copy without anchor is not modelled")
        target = anchor.Parent
        index = target.sheets.index(anchor) + (1 if After is not None else 0)
        clone = SheetModel(self.Name, target, self.Visible,
                           {key: CellModel(cell.Formula) for key, cell in self._cells.items()})
        target.sheets.insert(index, clone)
        return clone


class Collection:
    def __init__(self, items):
        self._items = items

    @property
    def Count(self):
        return len(self._items)

    def Item(self, index):
        return self._items[index - 1]


class NamesModel:
    def __init__(self, rows):
        self._rows = rows

    @property
    def Count(self):
        return len(self._rows)

    def Item(self, key):
        if isinstance(key, int):
            return self._rows[key - 1]
        for row in self._rows:
            if row.Name == key:
                return row
        raise KeyError(key)


class NameModel:
    def __init__(self, name, refers_to):
        self.Name = name
        self.RefersTo = refers_to


class AppModel:
    def __init__(self):
        self.DisplayAlerts = True
        self.EnableEvents = True
        self.AutomationSecurity = 1


class BookModel:
    def __init__(self, full_name, names=None, fail_on_copy=False):
        self.FullName = full_name
        self.Path = str(Path(full_name).parent)
        self.ReadOnly = False
        self.ProtectStructure = False
        self.FileFormat = 51
        self.Application = AppModel()
        self.sheets: list[SheetModel] = []
        self.names = list(names or [])
        self.copies = 0
        self.fail_on_copy = fail_on_copy

    @property
    def Worksheets(self):
        return Collection(self.sheets)

    @property
    def Sheets(self):
        return Collection(self.sheets)

    @property
    def Names(self):
        return NamesModel(self.names)

    def sheet(self, name):
        return next((sheet for sheet in self.sheets if sheet.Name == name), None)

    def SaveCopyAs(self, path):
        workbook = Workbook()
        workbook.remove(workbook.active)
        for sheet in self.sheets:
            written = workbook.create_sheet(sheet.Name)
            written.sheet_state = ("veryHidden" if sheet.Visible == 2
                                   else "hidden" if sheet.Visible == 0 else "visible")
            for (row, column), cell in sheet._cells.items():
                written.cell(row=row, column=column, value=cell.Formula or None)
        for item in self.names:
            # openpyxl 的 defined name 值不带前导 '='。
            workbook.defined_names.add(_defined_name(item.Name, item.RefersTo))
        workbook.save(path)

    def DeleteSheetLikeHost(self, name):
        """真实宿主删表后：引用它的公式与名称定义立刻变成 #REF!。"""
        pattern = re.compile(r"(?:'" + re.escape(name) + r"'|" + re.escape(name) + r")!", re.IGNORECASE)
        for sheet in self.sheets:
            if sheet.Name == name:
                continue
            for cell in sheet._cells.values():
                if isinstance(cell.Formula, str) and pattern.search(cell.Formula):
                    cell.Formula = pattern.sub("#REF!", cell.Formula)
        for item in self.names:
            if pattern.search(item.RefersTo):
                item.RefersTo = pattern.sub("#REF!", item.RefersTo)
        target = self.sheet(name)
        if target is not None:
            self.sheets.remove(target)


def _defined_name(name, refers_to):
    from openpyxl.workbook.defined_name import DefinedName
    return DefinedName(name, attr_text=refers_to.lstrip("="))


def _book_from_archive(path):
    """把归档读成一个可选表的替身宿主工作簿（只读使用，不写回）。"""
    workbook = load_workbook(path)
    book = BookModel(str(path))
    for title in workbook.sheetnames:
        sheet = workbook[title]
        state = sheet.sheet_state
        visible = -1 if state == "visible" else 2 if state == "veryHidden" else 0
        cells = {}
        for row in sheet.iter_rows():
            for cell in row:
                if cell.value is None:
                    continue
                cells[(cell.row, cell.column)] = CellModel(str(cell.value))
        book.sheets.append(SheetModel(title, book, visible, cells))
    for item in workbook.defined_names.values():
        ref = item.attr_text
        book.names.append(NameModel(item.name, ref if ref.startswith("=") else "=" + ref))
    workbook.close()
    return book


class Native:
    def __init__(self, book):
        self.book = book
        self.opened = []

    @contextmanager
    def workbook(self, request):
        yield self.book

    def open_copy(self, request, path):
        self.opened.append(path)

    @contextmanager
    def restore_session(self, request, archive):
        archive_book = _book_from_archive(archive)
        try:
            yield self.book, archive_book
        finally:
            archive_book.sheets.clear()


def make_book(book_path, *, hidden=(), extra_sheet=False):
    """执行前的现场：Sheet1 引用 Sheet2/Sheet3，还有一条工作簿级名称。"""
    book = BookModel(book_path, names=[NameModel("汇总", "=SUM(Sheet2!A1:A2)+SUM(Sheet3!A1)")])
    for name in ("Sheet1", "Sheet2", "Sheet3", "Sheet4"):
        book.sheets.append(SheetModel(name, book, 0 if name in hidden else -1))
    book.sheets[0].cell(1, 1).Formula = "=Sheet2!A1+Sheet3!A1"
    book.sheets[1].cell(1, 1).Formula = "1"
    book.sheets[1].cell(2, 1).Formula = "2"
    book.sheets[2].cell(1, 1).Formula = "=Sheet2!A1*2"
    book.sheets[3].cell(1, 1).Formula = "=Sheet2!A1"
    return book


def request(book, **updates):
    payload = dict(
        operationId="b" * 32, host="wps-et", hostWindowId=11,
        workbookPath=book.FullName,
        authorizedSheets=[sheet.Name for sheet in book.sheets],
        plan={"id": "delete-plan", "title": "删除中间三张", "summary": "留 Sheet1",
              "actions": [{"type": "deleteWorksheet", "sheet": "Sheet2"},
                          {"type": "deleteWorksheet", "sheet": "Sheet3"},
                          {"type": "deleteWorksheet", "sheet": "Sheet4"}]})
    payload.update(updates)
    return WorksheetDeleteCheckpointRequest.model_validate(payload)


@pytest.fixture
def env(tmp_path, monkeypatch):
    monkeypatch.setenv("EXCEL_BRO_CONFIG_DIR", str(tmp_path))
    book_path = str(tmp_path / "444.xlsx")
    book = make_book(book_path, hidden=("Sheet4",))
    native = Native(book)
    service = WorksheetCheckpointService(native)
    payload = request(book)
    # 先真实执行一次删除：归档、状态、回执全部走产品代码。
    receipt = service.execute(payload, "https://pane")
    assert receipt.status == "completed"
    for name in receipt.deletedSheets:
        book.DeleteSheetLikeHost(name)
    return service, native, book, payload


def test_restore_puts_sheets_back_in_place_with_objects_and_visibility(env):
    service, native, book, payload = env
    assert [sheet.Name for sheet in book.sheets] == ["Sheet1"]

    result = service.restore(payload.operationId, "https://pane")

    assert result.status == "completed", result.message
    assert result.restoredSheets == ["Sheet2", "Sheet3", "Sheet4"]
    assert [sheet.Name for sheet in book.sheets] == ["Sheet1", "Sheet2", "Sheet3", "Sheet4"]
    assert [sheet.Visible for sheet in book.sheets] == [-1, -1, -1, 0], "可见性必须与执行前一致"
    # 内容不只是"表在"：公式原文也回来了。
    assert book.sheet("Sheet2").cell(1, 1).Formula == "1"
    assert book.sheet("Sheet3").cell(1, 1).Formula == "=Sheet2!A1*2"
    # 原工作簿身份没变、没有打开任何新窗口。
    assert book.FullName.endswith("444.xlsx")
    assert native.opened == []


def test_restore_puts_sheets_back_before_a_later_survivor(tmp_path, monkeypatch):
    """删的是**中间一段**、后面还有幸存表：放回原位 ≠ 追加到末尾。

    只留 Sheet1 的现场分辨不出这两种实现（追加到末尾恰好等于原顺序），
    所以这里留一张 Sheet5 在后面 —— 位置判据必须挂在"它与末尾的差别"上。
    """
    monkeypatch.setenv("EXCEL_BRO_CONFIG_DIR", str(tmp_path))
    book_path = str(tmp_path / "with-tail.xlsx")
    book = BookModel(book_path)
    for name in ("Sheet1", "Sheet2", "Sheet3", "Sheet4", "Sheet5"):
        book.sheets.append(SheetModel(name, book))
    native = Native(book)
    service = WorksheetCheckpointService(native)
    payload = request(book)
    receipt = service.execute(payload, "https://pane")
    assert receipt.status == "completed", receipt.message
    for name in receipt.deletedSheets:
        book.DeleteSheetLikeHost(name)
    assert [sheet.Name for sheet in book.sheets] == ["Sheet1", "Sheet5"]

    result = service.restore(payload.operationId, "https://pane")

    assert result.status == "completed", result.message
    names = [sheet.Name for sheet in book.sheets]
    assert names == ["Sheet1", "Sheet2", "Sheet3", "Sheet4", "Sheet5"], (
        f"放回顺序必须与执行前一致，实际是 {names}")


def test_restore_repairs_ref_formulas_and_workbook_names(env):
    service, native, book, payload = env
    assert "#REF!" in book.sheet("Sheet1").cell(1, 1).Formula
    assert "#REF!" in book.sheet("Sheet4").cell(1, 1).Formula if book.sheet("Sheet4") else True

    result = service.restore(payload.operationId, "https://pane")

    assert result.status == "completed", result.message
    # 只放回表并不会自动修好 #REF!：验收必须看到公式真的被改回来。
    assert book.sheet("Sheet1").cell(1, 1).Formula == "=Sheet2!A1+Sheet3!A1"
    assert book.sheet("Sheet4").cell(1, 1).Formula == "=Sheet2!A1"
    assert result.repairedFormulas >= 1
    name = book.Names.Item("汇总")
    assert name.RefersTo == "=SUM(Sheet2!A1:A2)+SUM(Sheet3!A1)"
    assert result.repairedNames == 1


def test_restore_keeps_later_edits_on_survivors(env):
    service, native, book, payload = env
    book.sheet("Sheet1").cell(5, 5).Formula = "用户后来写的"
    result = service.restore(payload.operationId, "https://pane")
    assert result.status == "completed", result.message
    assert book.sheet("Sheet1").cell(5, 5).Formula == "用户后来写的"


def test_restore_refuses_when_same_name_sheet_exists(env):
    service, native, book, payload = env
    book.sheets.append(SheetModel("Sheet2", book))
    result = service.restore(payload.operationId, "https://pane")
    assert result.status == "conflict"
    assert "Sheet2" in result.message
    # 不覆盖、不静默成功：目录原样。
    assert [sheet.Name for sheet in book.sheets] == ["Sheet1", "Sheet2"]
    assert book.sheet("Sheet2").cell(1, 1).Formula == ""


def test_partial_restore_is_reported_and_retry_does_not_duplicate(env):
    service, native, book, payload = env
    # 让第三张表的复制失败：前两张已经放回去了。
    original_copy = SheetModel.Copy
    calls = {"n": 0}

    def flaky(self, Before=None, After=None):
        calls["n"] += 1
        if calls["n"] == 3:
            raise RuntimeError("copy failed")
        return original_copy(self, Before, After)

    SheetModel.Copy = flaky
    try:
        first = service.restore(payload.operationId, "https://pane")
    finally:
        SheetModel.Copy = original_copy
    assert first.status == "partial"
    assert first.restoredSheets == ["Sheet2", "Sheet3"]
    # A raised Copy is not proof that the host made no change. The retry
    # re-reads the directory and only proceeds once absence is established.
    assert first.unverifiedSheets == ["Sheet4"]
    assert [sheet.Name for sheet in book.sheets] == ["Sheet1", "Sheet2", "Sheet3"]

    retry = service.restore(payload.operationId, "https://pane")
    assert retry.status == "completed", retry.message
    assert [sheet.Name for sheet in book.sheets] == ["Sheet1", "Sheet2", "Sheet3", "Sheet4"], "重试不得重复造表"
    assert retry.restoredSheets.count("Sheet2") == 1


def test_second_restore_is_idempotent(env):
    service, native, book, payload = env
    first = service.restore(payload.operationId, "https://pane")
    again = service.restore(payload.operationId, "https://pane")
    assert again == first
    assert [sheet.Name for sheet in book.sheets] == ["Sheet1", "Sheet2", "Sheet3", "Sheet4"]


def test_restore_keeps_backup_copy_available(env):
    service, native, book, payload = env
    service.restore(payload.operationId, "https://pane")
    opened = service.open(payload.operationId, "https://pane")
    assert opened["opened"]
    assert native.opened and native.opened[0].name.startswith("recovered-")


def test_newer_deletion_blocks_older_restore(env):
    service, native, book, payload = env
    # 再执行一次删除（更晚），且尚未撤销。
    if book.sheet("Sheet4") is None:
        book.sheets.append(SheetModel("Sheet4", book))
    time.sleep(0.01)
    second = request(book, operationId="c" * 32,
                     authorizedSheets=["Sheet1", "Sheet4"],
                     plan={"id": "delete-later", "title": "再删一张", "summary": "删 Sheet4",
                           "actions": [{"type": "deleteWorksheet", "sheet": "Sheet4"}]})
    later = service.execute(second, "https://pane")
    assert later.status == "completed"

    with pytest.raises(ValueError) as blocked:
        service.restore(payload.operationId, "https://pane")
    assert "更晚" in str(blocked.value)


def test_damaged_checkpoint_never_writes(env):
    service, native, book, payload = env
    # 直接按配置根定位这一次的检查点：rglob 会把同一次运行里别的用例的记录也算进来。
    folder = Path(os.environ["EXCEL_BRO_CONFIG_DIR"]) / "worksheet-checkpoints" / payload.operationId
    archive = folder / "before.xlsx"
    assert archive.is_file()
    archive.write_bytes(b"not a zip")
    with pytest.raises(ValueError) as blocked:
        service.restore(payload.operationId, "https://pane")
    assert "校验失败" in str(blocked.value)
    assert [sheet.Name for sheet in book.sheets] == ["Sheet1"]


def test_incomplete_deletion_is_not_restorable(tmp_path, monkeypatch):
    monkeypatch.setenv("EXCEL_BRO_CONFIG_DIR", str(tmp_path))
    book_path = str(tmp_path / "incomplete.xlsx")
    book = make_book(book_path, extra_sheet=True)
    book.fail_on_copy = True
    service = WorksheetCheckpointService(Native(book))
    # 让归档校验失败 ⇒ 删除回执是 failed。
    original = BookModel.SaveCopyAs
    BookModel.SaveCopyAs = lambda self, path: Path(path).write_bytes(b"broken")
    try:
        receipt = service.execute(request(book), "https://pane")
    finally:
        BookModel.SaveCopyAs = original
    assert receipt.status == "failed"
    with pytest.raises(ValueError) as blocked:
        service.restore(receipt.operationId, "https://pane")
    assert "没有完整完成" in str(blocked.value)


def test_wps_reopened_in_new_process_restores_in_place_and_rejects_wrong_or_ambiguous_targets(tmp_path, monkeypatch):
    """复现并验证 WPS 关闭后由新进程重开原簿的原地撤销链路（含首次实例保护、同名异路径拒绝、归属不唯一零写入、失败后重试与重复撤销幂等）。"""
    import sys
    from types import SimpleNamespace
    from unittest.mock import Mock
    from server.app.excel_window_layout import WindowKey
    from server.app.worksheet_checkpoint import NativeWorksheetCheckpoint

    monkeypatch.setenv("EXCEL_BRO_CONFIG_DIR", str(tmp_path))
    monkeypatch.setattr("server.app.worksheet_checkpoint.time.sleep", lambda _: None)

    com = SimpleNamespace(CoInitialize=Mock(), CoUninitialize=Mock(), IID_IUnknown="iid-iunknown")
    monkeypatch.setitem(sys.modules, "pythoncom", com)
    rot = SimpleNamespace(app=None)

    def get_active(_prog_id):
        if rot.app is None:
            raise OSError("no ROT instance")
        return rot.app

    client = SimpleNamespace(GetActiveObject=Mock(side_effect=get_active))
    monkeypatch.setitem(sys.modules, "win32com", SimpleNamespace(client=client))
    monkeypatch.setitem(sys.modules, "win32com.client", client)

    win_state = SimpleNamespace(roots=[], children={}, owners={}, windows={})
    gui = SimpleNamespace(
        EnumWindows=lambda cb, arg: [cb(root, arg) for root in win_state.roots],
        EnumChildWindows=lambda root, cb, arg: [cb(child, arg) for child in win_state.children.get(root, [])],
        GetClassName=lambda hwnd: "EXCEL7" if hwnd in win_state.owners else "KPromeMainWindow",
        IsWindowVisible=lambda hwnd: True,
        IsWindow=lambda hwnd: hwnd in win_state.owners or hwnd in win_state.roots,
    )
    adapter = SimpleNamespace(
        gui=gui,
        _is_wps=lambda child: win_state.owners.get(child),
        _document_window=lambda child, visit: (
            None if win_state.windows.get(child) is None else visit(win_state.windows[child])
        ),
    )
    monkeypatch.setattr("server.app.excel_window_layout.WindowsExcelWindows", lambda: adapter)

    class WpsWorkbooks:
        def __init__(self, items, opened_archives):
            self._items = items
            self._opened = opened_archives

        def __iter__(self):
            return iter(self._items)

        @property
        def Count(self):
            return len(self._items)

        def Item(self, index):
            return self._items[index - 1]

        def Open(self, archive_path, _update_links, read_only):
            assert read_only is True
            loaded = _book_from_archive(archive_path)
            closed_flags = []
            loaded.Close = lambda save_changes=None: closed_flags.append(save_changes)
            self._opened.append((str(archive_path), closed_flags))
            return loaded

    def attach_wps_app(book, hwnd, opened_archives, *, omit_automation_security=False):
        class WpsApp:
            Hwnd = hwnd
            DisplayAlerts = True
            EnableEvents = True
            Workbooks = WpsWorkbooks([book], opened_archives)

            @property
            def ActiveWorkbook(self):
                raise AssertionError("restore must not fall back to ActiveWorkbook")

        if not omit_automation_security:
            WpsApp.AutomationSecurity = 1
        app = WpsApp()
        book.Application = app
        return app

    work_dir = tmp_path / "wps-live"
    work_dir.mkdir()
    book_path = str(work_dir / "STRUCTURE-WPS-05.xlsx")
    initial_book = BookModel(book_path)
    for name, cell_val in (("Keep", "101"), ("DropA", "221"), ("Control", "999"), ("DropB", "337")):
        sheet = SheetModel(name, initial_book, -1, {(2, 2): CellModel(cell_val)})
        if name in ("DropA", "DropB"):
            sheet.cell(3, 2).Formula = "=B2+1"
        initial_book.sheets.append(sheet)

    opened_initial = []
    rot.app = attach_wps_app(initial_book, 11, opened_initial)

    service = WorksheetCheckpointService(NativeWorksheetCheckpoint())
    delete_req = WorksheetDeleteCheckpointRequest.model_validate({
        "operationId": "c01aaaf8da4248a4a5771c6389ae77ca",
        "host": "wps-et",
        "hostWindowId": 11,
        "workbookPath": book_path,
        "workbookIdentity": f"wps-path:{book_path.lower()}",
        "conversationId": "conv-wps-05",
        "requestMessageId": "msg-wps-05",
        "authorizedSheets": ["Keep", "DropA", "Control", "DropB"],
        "plan": {
            "id": "plan-wps-05",
            "title": "删除 DropA 与 DropB",
            "summary": "保留 Keep、Control",
            "actions": [
                {"type": "deleteWorksheet", "sheet": "DropA"},
                {"type": "deleteWorksheet", "sheet": "DropB"},
            ],
        },
    })

    # 1) 首次删除时若 hostWindowId 不匹配，仍必须被拒绝且零改动。
    wrong_hwnd_req = delete_req.model_copy(
        update={"operationId": "f" * 32, "hostWindowId": 999, "requestMessageId": "msg-wrong-hwnd"}
    )
    failed_initial = service.execute(wrong_hwnd_req, "https://pane")
    assert failed_initial.status == "failed"
    assert "无法确认当前 WPS 实例" in failed_initial.message
    assert [s.Name for s in initial_book.sheets] == ["Keep", "DropA", "Control", "DropB"]

    # 2) 首次删除在正确 WPS 实例 (Hwnd=11) 上完成，保留完整归档。
    receipt = service.execute(delete_req, "https://pane")
    assert receipt.status == "completed", receipt.message
    assert [s.Name for s in initial_book.sheets] == ["Keep", "Control"]

    # 模拟关闭原 WPS 进程，由新 WPS 进程 (Hwnd=77, PID=4040) 重开同一文件。
    reopened_book = BookModel(book_path)
    reopened_book.sheets.append(SheetModel("Keep", reopened_book, -1, {(2, 2): CellModel("101")}))
    reopened_book.sheets.append(SheetModel("Control", reopened_book, -1, {(2, 2): CellModel("999")}))
    opened_reopened = []
    reopened_app = attach_wps_app(reopened_book, 77, opened_reopened, omit_automation_security=True)
    rot.app = None

    copy_calls = []
    original_copy = SheetModel.Copy
    monkeypatch.setattr(
        SheetModel,
        "Copy",
        lambda self, Before=None, After=None: (copy_calls.append(self.Name), original_copy(self, Before, After))[1],
    )

    # 3) 同名异路径工作簿打开时，撤销必须拒绝且零写入。
    other_dir = tmp_path / "other-dir"
    other_dir.mkdir()
    same_name_other_book = BookModel(str(other_dir / "STRUCTURE-WPS-05.xlsx"))
    same_name_other_book.sheets.append(SheetModel("Keep", same_name_other_book, -1))
    other_opened = []
    other_app = attach_wps_app(same_name_other_book, 88, other_opened)
    win_state.roots = [300]
    win_state.children = {300: [301]}
    win_state.owners = {301: WindowKey(301, 5050)}
    win_state.windows = {301: SimpleNamespace(ActiveSheet=SimpleNamespace(Parent=same_name_other_book), Application=other_app)}

    rejected_other = service.restore(delete_req.operationId, "https://pane")
    assert rejected_other.status == "failed"
    assert rejected_other.restoredSheets == []
    assert copy_calls == [] and other_opened == []

    # 4) 两个 WPS 实例同时持有同路径候选（归属不唯一）时，必须在写入前停止。
    twin_book = BookModel(book_path)
    twin_book.sheets.append(SheetModel("Keep", twin_book, -1))
    twin_opened = []
    twin_app = attach_wps_app(twin_book, 99, twin_opened)
    win_state.roots = [400, 500]
    win_state.children = {400: [401], 500: [501]}
    win_state.owners = {401: WindowKey(401, 4040), 501: WindowKey(501, 6060)}
    win_state.windows = {
        401: SimpleNamespace(ActiveSheet=SimpleNamespace(Parent=reopened_book), Application=reopened_app),
        501: SimpleNamespace(ActiveSheet=SimpleNamespace(Parent=twin_book), Application=twin_app),
    }

    rejected_ambiguous = service.restore(delete_req.operationId, "https://pane")
    assert rejected_ambiguous.status == "failed"
    assert "无法唯一定位" in rejected_ambiguous.message
    assert rejected_ambiguous.restoredSheets == []
    assert copy_calls == [] and opened_reopened == [] and twin_opened == []

    # 5) 唯一新 WPS 进程打开原工作簿（即使此前已有 failed 恢复记录且旧 hostWindowId 仍为 11），原地撤销成功。
    win_state.roots = [400]
    win_state.children = {400: [401]}
    win_state.owners = {401: WindowKey(401, 4040)}
    win_state.windows = {401: SimpleNamespace(ActiveSheet=SimpleNamespace(Parent=reopened_book), Application=reopened_app)}

    restored = service.restore(delete_req.operationId, "https://pane")
    assert restored.status == "completed", restored.message
    assert restored.restoredSheets == ["DropA", "DropB"]
    assert [s.Name for s in reopened_book.sheets] == ["Keep", "DropA", "Control", "DropB"]
    assert reopened_book.sheet("DropA").cell(2, 2).Formula == "221"
    assert reopened_book.sheet("DropA").cell(3, 2).Formula == "=B2+1"
    assert reopened_book.sheet("DropB").cell(2, 2).Formula == "337"
    assert reopened_book.sheet("DropB").cell(3, 2).Formula == "=B2+1"
    assert reopened_book.sheet("Control").cell(2, 2).Formula == "999"
    assert copy_calls == ["DropA", "DropB"]
    assert len(opened_reopened) == 1 and opened_reopened[0][1] == [False]

    saved_state = json.loads(
        (tmp_path / "worksheet-checkpoints" / delete_req.operationId / "state.json").read_text(encoding="utf-8")
    )
    assert saved_state["request"]["hostWindowId"] == 11, "不得篡改首次删除保存的 hostWindowId"

    # 6) 重复撤销幂等返回，不再打开归档或复制出第二套工作表。
    win_state.roots = []
    again = service.restore(delete_req.operationId, "https://pane")
    assert again == restored
    assert copy_calls == ["DropA", "DropB"]
    assert len(opened_reopened) == 1


def test_restore_rejects_unrelated_workbook_replaced_at_same_path(env):
    service, _native, book, payload = env
    book.sheets[:] = [SheetModel("CompletelyUnrelated", book, -1)]
    result = service.restore(payload.operationId, "https://pane")
    assert result.status == "failed"
    assert "工作表结构与本次检查点不匹配" in result.message
    assert result.restoredSheets == []
    assert [s.Name for s in book.sheets] == ["CompletelyUnrelated"]

