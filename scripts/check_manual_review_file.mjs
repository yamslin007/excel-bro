// Offline verification only. Builds a synthetic in-memory workbook with the
// production browser serializer and opens it with an independent OOXML reader.
// No real Office host, workbook, service, or on-disk spreadsheet is involved.
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import path from 'node:path';
import { spawnSync } from 'node:child_process';
import { build } from 'esbuild';

const root = path.resolve(import.meta.dirname, '..');
const bundle = await build({ entryPoints: [path.join(root, 'apps/excel-addin/src/manualReviewFile.ts')],
  bundle: true, platform: 'node', format: 'cjs', write: false });
const module = {exports: {}};
new Function('module', 'exports', 'require', bundle.outputFiles[0].text)(module, module.exports, createRequire(import.meta.url));
const source = {id: 'synthetic', name: 'Synthetic', address: 'B5:D6', startRow: 5, startColumn: 2,
  values: [['LOCAL_PRIVATE_SENTINEL', 7, 8], ['=LITERAL', true, 99]],
  formulas: [['LOCAL_PRIVATE_SENTINEL', 7, '=C5+1'], ['=LITERAL', true, 99]],
  formulaCells: ['D5'], numberFormat: [['General', '0.00', '0.00'], ['@', 'General', 'General']],
  properties: [[{format: {font: {name: 'Arial', bold: true, size: 12}, fill: {color: '#FFF000'},
    wrapText: true, borders: {bottom: {style: 'Continuous', weight: 'Medium', color: '#000000'}}}}, {}, {}], [{}, {}, {}]],
  rowHeights: [24, 30], columnWidths: [60, 90, 120]};
const before = JSON.stringify(source);
const nonce = 'EB_' + 'a'.repeat(20);
const artifact = module.exports.buildBeforeReviewWorkbook([source], 20000, 8388608, nonce, 'Synthetic');
assert.equal(JSON.stringify(source), before);
const check = spawnSync(process.argv[2] || path.join(root, '.venv/Scripts/python.exe'), ['-c', `
import base64, io, sys, zipfile
from openpyxl import load_workbook
raw = base64.b64decode(sys.stdin.read())
book = load_workbook(io.BytesIO(raw), data_only=False)
assert book.sheetnames == ['Synthetic']
sheet = book.active
assert sheet['B5'].value == 'LOCAL_PRIVATE_SENTINEL'
assert sheet['B6'].value == '=LITERAL' and sheet['B6'].data_type == 's'
assert sheet['C6'].value is True
assert sheet['D5'].value == 8 and sheet['D5'].data_type == 'n'
assert sheet['D6'].value == 99
assert not any(cell.data_type == 'f' for row in sheet for cell in row)
assert sheet['B5'].font.name == 'Arial' and sheet['B5'].font.bold
assert sheet['B5'].alignment.wrap_text
assert sheet['B5'].border.bottom.style == 'medium'
assert sheet['B5'].fill.fgColor.rgb == 'FFFFF000'
assert sheet['C5'].number_format == '0.00'
assert sheet.row_dimensions[5].height == 24
assert sheet.column_dimensions['C'].width > 0
assert not any('external' in n.lower() or 'vba' in n.lower() for n in zipfile.ZipFile(io.BytesIO(raw)).namelist())
print('Independent OOXML reader: cached values, literal text and before formats passed. No real workbook accessed.')
`], {input: artifact.base64, encoding: 'utf8', cwd: root});
assert.equal(check.status, 0, check.stderr || check.stdout || check.error?.message);
process.stdout.write(check.stdout);
