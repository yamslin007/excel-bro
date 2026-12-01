"""The reader is driven through real dispatch ids, so the fake host has to answer them.

`GetIDsOfNames` raises for anything the reader should not be asking (merges,
formulas, values): a regression that starts interrogating those blows up here.
"""
from types import SimpleNamespace

import pytest

from server.app.excel_live_review_format import read_live_format

NONE, SOLID = -4142, 1
NAMES = ('Offset', 'Resize', 'Rows', 'Item', 'EntireRow', 'Hidden',
         'UseStandardHeight', 'RowHeight', 'Interior', 'Pattern')
DISPATCH = {name: 100 + index for index, name in enumerate(NAMES)}


class FakeInterior:
    def __init__(self, block):
        self._block = block

    def GetIDsOfNames(self, name):
        return DISPATCH[name]

    def Invoke(self, dispid, lcid, flags, wanted, *args):
        if dispid != DISPATCH['Pattern']:
            raise AssertionError('the reader may only ask a block for its pattern')
        self._block.sheet.pattern_reads += 1
        patterns = self._block.patterns()
        # Excel answers Null for a mixed block; an unreadable cell is Null too.
        return next(iter(patterns)) if patterns and len(patterns) == 1 else None


class FakeRow:
    def __init__(self, sheet, index):
        self.sheet, self.index = sheet, index

    def GetIDsOfNames(self, name):
        return DISPATCH[name]

    def Invoke(self, dispid, lcid, flags, wanted, *args):
        hidden, standard, height = self.sheet.row_specs[self.index]
        if dispid == DISPATCH['EntireRow']:
            return self
        if dispid == DISPATCH['Hidden']:
            return hidden
        if dispid == DISPATCH['UseStandardHeight']:
            return standard
        if dispid == DISPATCH['RowHeight']:
            return height
        if dispid == DISPATCH['Interior']:
            return FakeInterior(FakeRange(self.sheet, 0, 0, 1, 1))
        raise AssertionError(f'unexpected row property {dispid}')


class FakeRows:
    def __init__(self, sheet):
        self.sheet = sheet

    def GetIDsOfNames(self, name):
        return DISPATCH[name]

    def Invoke(self, dispid, lcid, flags, wanted, *args):
        assert dispid == DISPATCH['Item']
        return FakeRow(self.sheet, args[0] - 1)


class FakeRange:
    def __init__(self, sheet, top, left, rows, columns):
        self.sheet, self.top, self.left, self.rows, self.columns = sheet, top, left, rows, columns

    @property
    def _oleobj_(self):
        return self

    def patterns(self):
        cells = [(r, c) for r in range(self.top, self.top + self.rows)
                 for c in range(self.left, self.left + self.columns)]
        if any(position in self.sheet.broken for position in cells):
            # A cell the host will not describe makes its block non-uniform.
            return None
        return {self.sheet.patterns[r][c] for r, c in cells}

    def GetIDsOfNames(self, name):
        return DISPATCH[name]

    def Invoke(self, dispid, lcid, flags, wanted, *args):
        if dispid == DISPATCH['Offset']:
            return FakeRange(self.sheet, self.top + args[0], self.left + args[1], self.rows, self.columns)
        if dispid == DISPATCH['Resize']:
            return FakeRange(self.sheet, self.top, self.left, args[0], args[1])
        if dispid == DISPATCH['Rows']:
            return FakeRows(self.sheet)
        if dispid == DISPATCH['Interior']:
            return FakeInterior(self)
        raise AssertionError(f'unexpected range member {dispid}')


class FakeSheet:
    def __init__(self, patterns, row_specs=None, broken=()):
        self.patterns = patterns
        self.row_specs = row_specs or [(False, True, 15.0)] * len(patterns)
        self.broken = set(broken)
        self.pattern_reads = 0
        self.range_calls = 0

    @property
    def Cells(self):
        return SimpleNamespace(Item=lambda row, column: (row, column))

    def Range(self, first, last):
        self.range_calls += 1
        return FakeRange(self, first[0] - 1, first[1] - 1, last[0] - first[0] + 1, last[1] - first[1] + 1)


def request(start_row, start_column, rows, columns):
    return SimpleNamespace(startRow=start_row, startColumn=start_column, rowCount=rows, columnCount=columns)


def fills_of(sheet):
    return [cell['pattern'] for row in
            read_live_format(sheet, request(1, 1, len(sheet.patterns), len(sheet.patterns[0])), 2)['fills']
            for cell in row]


def test_a_uniform_canvas_costs_one_host_read_per_band_not_one_per_cell():
    sheet = FakeSheet([[NONE] * 6 for _ in range(40)])
    assert set(fills_of(sheet)) == {'None'}
    # 逐格读在真机上是 3 ms/格；整块问一次就该结束。
    assert sheet.range_calls == 1
    assert sheet.pattern_reads <= 8


def test_unfilled_and_white_filled_are_told_apart_by_the_pattern():
    # 两者报出来的颜色都是白，只有 Pattern 分得开，不许合并成同一个答案。
    sheet = FakeSheet([[SOLID, NONE]])
    assert fills_of(sheet) == ['Solid', 'None']


def test_one_odd_cell_inside_an_uniform_row_is_found_without_walking_the_row():
    patterns = [[NONE] * 6 for _ in range(4)]
    patterns[2][1] = SOLID
    sheet = FakeSheet(patterns)
    fills = read_live_format(sheet, request(1, 1, 4, 6), 2)['fills']
    assert fills[2][1] == {'pattern': 'Solid'}
    assert [cell['pattern'] for cell in fills[2]] == ['None', 'Solid', 'None', 'None', 'None', 'None']
    assert sheet.pattern_reads < 4 * 6


def test_a_header_band_of_a_different_fill_keeps_its_pattern():
    sheet = FakeSheet([[SOLID] * 3, [NONE] * 3, [NONE] * 3])
    assert fills_of(sheet) == ['Solid'] * 3 + ['None'] * 6


def test_custom_height_standard_and_hidden_rows_are_reported_as_such():
    sheet = FakeSheet([[NONE]], row_specs=[(False, False, 42.5)])
    assert read_live_format(sheet, request(1, 1, 1, 1), 2)['rows'] == [
        {'height': 42.5, 'customHeight': True, 'hidden': False}]
    sheet = FakeSheet([[NONE]], row_specs=[(True, True, 15.0)])
    assert read_live_format(sheet, request(1, 1, 1, 1), 2)['rows'] == [
        {'height': 0.0, 'customHeight': True, 'hidden': True}]


def test_an_unsupported_pattern_is_named_instead_of_flattened():
    sheet = FakeSheet([[9, SOLID]])
    assert fills_of(sheet) == ['Unsupported', 'Solid']


def test_a_cell_the_host_will_not_describe_is_named_instead_of_guessed():
    sheet = FakeSheet([[NONE, NONE]], broken={(0, 1)})
    assert fills_of(sheet) == ['None', 'Unsupported']


@pytest.mark.parametrize(('rows', 'columns'), [(200, 101), (1, 20001)])
def test_canvas_beyond_the_pattern_budget_is_rejected_before_touching_the_host(rows, columns):
    sheet = FakeSheet([[NONE]])
    with pytest.raises(ValueError):
        read_live_format(sheet, request(1, 1, rows, columns), 2)
    assert sheet.range_calls == 0


@pytest.mark.parametrize(('start_row', 'start_column'), [(1048576, 1), (1, 16384)])
def test_canvas_outside_the_grid_is_rejected(start_row, start_column):
    sheet = FakeSheet([[NONE, NONE], [NONE, NONE]])
    with pytest.raises(ValueError):
        read_live_format(sheet, request(start_row, start_column, 2, 2), 2)
    assert sheet.range_calls == 0


def test_a_sheet_of_distinct_fills_stops_at_the_read_budget_instead_of_crawling():
    # 每格都不同时二分退化成逐格，必须停手并如实拒绝，而不是让写前多等十几秒。
    patterns = [[SOLID if (row + column) % 2 else NONE for column in range(80)] for row in range(80)]
    with pytest.raises(ValueError):
        read_live_format(FakeSheet(patterns), request(1, 1, 80, 80), 2)


def test_an_impossible_row_height_is_refused_rather_than_written():
    sheet = FakeSheet([[NONE]], row_specs=[(False, False, float('nan'))])
    with pytest.raises(ValueError):
        read_live_format(sheet, request(1, 1, 1, 1), 2)
