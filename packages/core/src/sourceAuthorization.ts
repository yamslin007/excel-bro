import { parseQueryRange } from './queryRange';
import type { AuthorizedTarget } from './authorizedTarget';

export function sourceAuthorizationStatus(status: 'waiting' | 'deferred' | 'running' | 'completed' | 'blocked'): string {
  return status === 'completed' ? '原查询已接续；结果见本轮回复。'
    : status === 'running' ? '已提交选表授权，正在继续原查询。'
    : status === 'deferred' ? '原查询等待选择来源工作表，已稍后处理。'
    : status === 'blocked' ? '原查询保持暂停；具体原因见输入区。'
    : '原查询等待选择来源工作表；请在输入区继续。';
}

/** Semantic query targets come from the structured intent, never prompt text or UI wording. */
export function querySourceNames(args: { sheets?: readonly string[] | null; range?: string | null }, catalog: readonly string[]): string[] {
  const range = args.range ? parseQueryRange(args.range) : null;
  const names = [...new Set([...(args.sheets ?? []), ...(range?.sheet ? [range.sheet] : [])])];
  if (names.some(name => !catalog.includes(name))) throw new Error('请求的来源工作表已不存在，请核对原任务。');
  if (range?.sheet && args.sheets?.length && (args.sheets.length !== 1 || args.sheets[0] !== range.sheet))
    throw new Error('查询的工作表与区域不一致，尚未读取来源。');
  return names;
}

export function missingQuerySources(required: readonly string[], authorized: readonly string[]): string[] {
  return required.filter(name => !authorized.includes(name));
}

/** Metadata captured before opening the picker is not consent. It only detects replacement. */
export function verifySourceCatalog(expected: AuthorizedTarget, actual: AuthorizedTarget, required: readonly string[]): string | null {
  if (expected.fileKey !== actual.fileKey || !expected.fileRef || expected.fileRef !== actual.fileRef)
    return '工作簿已变化或身份无法核实，未继续原查询。';
  for (const name of required) {
    const before = expected.sheets.find(sheet => sheet.name === name);
    const after = actual.sheets.find(sheet => sheet.name === name);
    if (!before || !after || before.id !== after.id) return `来源工作表「${name}」身份已变化，未继续原查询。`;
  }
  return null;
}

export function verifySourceSelection(expected: AuthorizedTarget, actual: AuthorizedTarget, required: readonly string[]): string | null {
  const issue = verifySourceCatalog(expected, actual, required);
  if (issue) return issue;
  const selected = actual.sheets.filter(sheet => actual.selected.includes(sheet.id)).map(sheet => sheet.name);
  const missing = missingQuerySources(required, selected);
  return missing.length ? `尚未选择来源工作表：${missing.join('、')}。原查询仍暂停。` : null;
}

/** A query may use less than the authorized selection, never the other way round. */
export function sameQueryReadTarget(expected: { sheets?: readonly string[] | null; range?: string | null }, actual: { sheets?: readonly string[] | null; range?: string | null }, catalog: readonly string[]): boolean {
  try {
    const a = querySourceNames(expected, catalog).sort(), b = querySourceNames(actual, catalog).sort();
    const er = expected.range ? parseQueryRange(expected.range) : null;
    const ar = actual.range ? parseQueryRange(actual.range) : null;
    if (a.length === 0 || JSON.stringify(a) !== JSON.stringify(b)) return false;
    if (!er && !ar) return true;
    return Boolean(er && ar) &&
      er!.startRow === ar!.startRow && er!.startColumn === ar!.startColumn &&
      er!.rowCount === ar!.rowCount && er!.columnCount === ar!.columnCount;
  } catch { return false; }
}
