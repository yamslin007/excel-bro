"""Read only format metadata of one verified, saved worksheet ZIP part.

No cell values/formulas, other worksheet parts, workbook writes, or path supplied
by the client. The native adapter must verify Saved and window identity around
this read; otherwise the file is not evidence of the current worksheet.
"""
from pathlib import Path
from io import BytesIO
import math
import posixpath
import zipfile
import xml.etree.ElementTree as ET

from .capabilities import capability_int

NS = {'s': 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'


def read_saved_review_format(path: str, sheet_name: str, start_row: int, start_column: int,
                             row_count: int, column_count: int) -> dict:
    if (row_count < 1 or column_count < 1 or start_row < 1 or start_column < 1
        or start_row+row_count-1 > 1048576 or start_column+column_count-1 > 16384
        or row_count * column_count > capability_int('excelNativeComparison', 'maxCells')):
        raise ValueError('format metadata limit')
    source = Path(path)
    if source.suffix.lower() != '.xlsx':
        raise ValueError('xlsx required')
    stamp = source.stat()
    # Bound compressed input as well as each expanded XML part.
    if stamp.st_size > capability_int('worksheetCheckpoint', 'maxBytes'):
        raise ValueError('file limit')
    blob = source.read_bytes()
    with zipfile.ZipFile(BytesIO(blob)) as archive:
        if len(archive.infolist()) > capability_int('worksheetCheckpoint', 'maxZipEntries'):
            raise ValueError('entry limit')
        def read(name):
            info = archive.getinfo(name)
            if info.file_size > capability_int('excelNativeComparison', 'maxBytes'):
                raise ValueError('format part limit')
            data = archive.read(name)
            if b'<!DOCTYPE' in data.upper() or b'<!ENTITY' in data.upper():
                raise ValueError('entities forbidden')
            return ET.fromstring(data)
        book = read('xl/workbook.xml')
        matches = [s for s in book.find('s:sheets', NS) if s.get('name') == sheet_name]
        if len(matches) != 1:
            raise ValueError('worksheet ambiguous')
        rid = matches[0].get('{'+REL+'}id')
        rels = [r for r in read('xl/_rels/workbook.xml.rels') if r.get('Id') == rid]
        if len(rels) != 1 or rels[0].get('TargetMode') == 'External':
            raise ValueError('worksheet relationship')
        target = rels[0].get('Target', '')
        target = posixpath.normpath(target.lstrip('/') if target.startswith('/') else 'xl/'+target)
        if not target.startswith('xl/worksheets/') or not target.endswith('.xml'):
            raise ValueError('worksheet part')
        # Never open any other worksheet ZIP member.
        sheet, styles = read(target), read('xl/styles.xml')
        fmt = sheet.find('s:sheetFormatPr', NS)
        default_height = float(fmt.get('defaultRowHeight', '15')) if fmt is not None else 15.0
        rows = {int(r.get('r')): r for r in sheet.findall('s:sheetData/s:row', NS)}
        columns = sheet.findall('s:cols/s:col', NS)
        xfs, fills = list(styles.find('s:cellXfs', NS)), list(styles.find('s:fills', NS))
        result_rows, result_fills = [], []
        for row in range(start_row, start_row+row_count):
            node = rows.get(row)
            height = float(node.get('ht', str(default_height))) if node is not None else default_height
            if not math.isfinite(height) or not 0 <= height <= 409:
                raise ValueError('row height')
            result_rows.append({'height': height,
                'customHeight': node is not None and node.get('customHeight') in ('1', 'true'),
                'hidden': node is not None and node.get('hidden') in ('1', 'true')})
            cells = {c.get('r'): c for c in node.findall('s:c', NS)} if node is not None else {}
            row_fills = []
            for col in range(start_column, start_column+column_count):
                n, letters = col, ''
                while n:
                    n, rem = divmod(n-1, 26); letters = chr(65+rem)+letters
                cell = cells.get(f'{letters}{row}')
                column_style = next((c.get('style', '0') for c in columns
                    if int(c.get('min')) <= col <= int(c.get('max'))), '0')
                inherited = node.get('s', column_style) if node is not None else column_style
                index = int(cell.get('s', inherited)) if cell is not None else int(inherited)
                fill = fills[int(xfs[index].get('fillId', '0'))].find('s:patternFill', NS)
                pattern = fill.get('patternType', 'none') if fill is not None else 'unsupported'
                row_fills.append({'pattern': {'none':'None', 'solid':'Solid'}.get(pattern, 'Unsupported')})
            result_fills.append(row_fills)
    after = source.stat()
    if (stamp.st_size, stamp.st_mtime_ns) != (after.st_size, after.st_mtime_ns):
        raise ValueError('file changed')
    return {'version': 1, 'rows': result_rows, 'fills': result_fills}
