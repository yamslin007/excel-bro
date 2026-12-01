"""Project the displayed format of a live range, saved or not.

`excel_saved_review_format` can only speak about the workbook on disk, so an
unsaved edit loses every fill, font color and row height. Excel's own object
model still knows what is on screen, with one caveat this module exists for:
the host reports a white *color* for an unfilled cell just as readily as for a
cell painted white. `Interior.Pattern` is the only witness that separates them,
so the pattern decides here and the fill color is never consulted — the copy
writer takes the displayed color from the caller's own capture.

Name, size, borders and alignment also come from the caller. This module is a
witness for what the caller cannot see, not a second opinion about formats it
already read: two lists that both claim to describe the same cell would drift.

Reading is by halves, not by cell. `Interior.Pattern` answers for a whole block
— a real value when the block is uniform, Null when it is mixed — so a sheet of
uniform bands costs a few dozen calls. Asking cell by cell costs ~3 ms each
(measured on Excel 16: 1024 cells took 26 s, and this runs before every write),
so the cell-by-cell walk only ever happens inside a block that came back mixed.
SpreadsheetML (`Value(11)`) is one call and was the other candidate, but a merge
inside the rectangle makes it repeat and drop rows, so it is not a witness.
"""

import math

from .capabilities import capability_int

# xlNone / xlSolid. Any other pattern (gradient, hatch) is reported as
# Unsupported so the caller can drop the whole fill column instead of painting
# a flat colour over a texture it cannot reproduce.
FILL_PATTERNS = {-4142: 'None', 1: 'Solid'}
# Excel accepts method|propertyget on the Offset/Resize accessors.
_METHOD = 3
_PROPERTY_GET = 2


def read_live_format(sheet, request, com_property_get):
    first_row, first_column = request.startRow, request.startColumn
    rows, columns = request.rowCount, request.columnCount
    if (rows * columns > capability_int('excelNativeComparison', 'maxLivePatternCells')
            or first_row + rows - 1 > 1048576 or first_column + columns - 1 > 16384):
        raise ValueError('live format range limit')
    region = sheet.Range(sheet.Cells.Item(first_row, first_column),
                         sheet.Cells.Item(first_row + rows - 1, first_column + columns - 1))
    # Merged cells and formulas are read like any other cell: a block answer
    # does not depend on either, unlike the SpreadsheetML path.
    formats = _Formats(region, capability_int('excelNativeComparison', 'maxLivePatternReads'))
    return {'version': 1,
            'rows': [formats.row(index) for index in range(1, rows + 1)],
            'fills': _fills(formats, region, rows, columns, com_property_get)}


def _fills(formats, region, rows, columns, com_property_get):
    grid = [['Unsupported'] * columns for _ in range(rows)]
    pending = [(region._oleobj_, 0, 0, rows, columns)]
    while pending:
        node, row, column, height, width = pending.pop()
        pattern = formats.pattern(node, com_property_get)
        if isinstance(pattern, int):
            name = FILL_PATTERNS.get(pattern, 'Unsupported')
            for index in range(row, row + height):
                grid[index][column:column + width] = [name] * width
            continue
        if height * width == 1:
            # One cell cannot be mixed; if the host still will not name its
            # pattern, say so rather than paint a colour nobody verified.
            grid[row][column] = 'Unsupported'
        elif height >= width:
            half = height // 2
            pending.append((formats.block(row, column, half, width), row, column, half, width))
            pending.append((formats.block(row + half, column, height - half, width),
                            row + half, column, height - half, width))
        else:
            half = width // 2
            pending.append((formats.block(row, column, height, half), row, column, height, half))
            pending.append((formats.block(row, column + half, height, width - half),
                            row, column + half, height, width - half))
    return [[{'pattern': name} for name in line] for line in grid]


class _Formats:
    """Resolve every name once: a fresh attribute lookup costs ~2 ms per call.

    DISPIDs belong to the interface, not the object, so the ids taken from one
    sample Range/Interior apply to every block derived from it.
    """

    def __init__(self, region, budget):
        root = region._oleobj_
        rows = root.Invoke(root.GetIDsOfNames('Rows'), 0, _PROPERTY_GET, True)
        row = rows.Invoke(rows.GetIDsOfNames('Item'), 0, _PROPERTY_GET, True, 1)
        interior = row.Invoke(row.GetIDsOfNames('Interior'), 0, _PROPERTY_GET, True)
        self._ids = {
            'offset': root.GetIDsOfNames('Offset'), 'resize': root.GetIDsOfNames('Resize'),
            'rows': root.GetIDsOfNames('Rows'), 'item': rows.GetIDsOfNames('Item'),
            'entire': row.GetIDsOfNames('EntireRow'), 'hidden': row.GetIDsOfNames('Hidden'),
            'standard': row.GetIDsOfNames('UseStandardHeight'), 'height': row.GetIDsOfNames('RowHeight'),
            'interior': row.GetIDsOfNames('Interior'), 'pattern': interior.GetIDsOfNames('Pattern'),
        }
        self._root = root
        self._budget = budget
        self.reads = 0

    def block(self, row, column, rows, columns):
        shifted = self._root.Invoke(self._ids['offset'], 0, _METHOD, True, row, column)
        return shifted.Invoke(self._ids['resize'], 0, _METHOD, True, rows, columns)

    def pattern(self, node, com_property_get):
        self.reads += 1
        if self.reads > self._budget:
            raise ValueError('live format needs per-cell detail')
        interior = node.Invoke(self._ids['interior'], 0, com_property_get, True)
        return interior.Invoke(self._ids['pattern'], 0, com_property_get, True)

    def row(self, index):
        band = self._root.Invoke(self._ids['rows'], 0, _PROPERTY_GET, True
                                 ).Invoke(self._ids['item'], 0, _PROPERTY_GET, True, index)
        if band.Invoke(self._ids['entire'], 0, _PROPERTY_GET, True
                       ).Invoke(self._ids['hidden'], 0, _PROPERTY_GET, True) is True:
            # A hidden row keeps no usable height; say so instead of reporting 0
            # as if the user had dragged it shut.
            return {'height': 0.0, 'customHeight': True, 'hidden': True}
        height = float(band.Invoke(self._ids['height'], 0, _PROPERTY_GET, True))
        if not math.isfinite(height) or not 0 <= height <= 409:
            raise ValueError('live format row height unavailable')
        standard = band.Invoke(self._ids['standard'], 0, _PROPERTY_GET, True) is True
        return {'height': height, 'customHeight': not standard, 'hidden': False}
