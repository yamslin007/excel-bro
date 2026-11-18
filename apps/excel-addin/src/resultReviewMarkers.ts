import type { AnalysisPlan } from './contracts';
import { currentOfficeWorkbookIdentity } from './excel';
import { reviewMarkStyleForPlan, REVIEW_MARK_COLORS } from '@excel-bro/core/reviewMarkStyle';
import {createReviewMarkRecords, isReviewMarkFormula, type ReviewMarkRecord} from '@excel-bro/core/reviewMarkRecords';

export type ExcelResultMarks = ReviewMarkRecord & {
  ready?: boolean;
  entries: Array<{ sheet: string; range: string; id: string; sheetId?: string }>;
};

/**
 * 标记归属的**持久记录**。
 *
 * 刷新/重载之后内存里的 `marks` 就没了，但工作簿里的条件格式规则还在。没有这份
 * 记录，那些规则就成了"无主标记"：用户只能看到一圈边框，加载项既认不出也不敢清。
 *
 * **只存归属**：工作表名、区域、规则 id、以及本次随机公式（真正的归属凭据）。
 * 不存单元格值、公式或任何业务内容 —— 这份记录会进 localStorage，属于本机可读数据。
 */
const STORAGE_KEY = 'excel-bro.reviewMarks.v1';
type StoredMarks = { v: 1 } & ExcelResultMarks;

function parseMarks(value: unknown): ExcelResultMarks | null {
  if (!value || typeof value !== 'object') return null;
  const record = value as ExcelResultMarks;
  if (typeof record.identity !== 'string' || typeof record.formula !== 'string' ||
      !isReviewMarkFormula(record.formula) || (record.executionId !== undefined && typeof record.executionId !== 'string') ||
      (record.ready !== undefined && typeof record.ready !== 'boolean') || !Array.isArray(record.entries) ||
      !record.entries.every(entry => entry && typeof entry.sheet === 'string' &&
        typeof entry.range === 'string' && typeof entry.id === 'string' &&
        (entry.sheetId === undefined || typeof entry.sheetId === 'string'))) return null;
  return record;
}

function readStored(): StoredMarks | null {
  try {
    const raw = globalThis.localStorage?.getItem(STORAGE_KEY);
    if (!raw) return null;
    const parsed = JSON.parse(raw) as StoredMarks;
    return parsed?.v === 1 && parseMarks(parsed) ? parsed : null;
  } catch { return null; }
}

export const excelReviewMarkRecords = createReviewMarkRecords<ExcelResultMarks>('office', parseMarks, () => {
  const legacy = readStored();
  return legacy ? [{identity:legacy.identity, formula:legacy.formula, entries:legacy.entries}] : [];
});

/** 读取遗留归属记录（不触碰工作簿）。 */
export function loadExcelResultMarks(): ExcelResultMarks | null {
  return excelReviewMarkRecords.list().at(-1) ?? null;
}

/** A separate conditional-format rule, never an overwrite of the user's direct fill. */
export async function markExcelResult(plan: AnalysisPlan, identity: string, executionId?: string): Promise<ExcelResultMarks> {
  if (!identity || currentOfficeWorkbookIdentity() !== identity) throw new Error('标记目标工作簿已变化。');
  const formula = `=N("EB_REVIEW_${crypto.randomUUID().replace(/-/g, '')}")=0`;
  const marks: ExcelResultMarks = { identity, formula, executionId, ready: false, entries: [] };
  // 按整份计划的重叠关系一次算清每个区域该用哪种标记（不是逐个动作判）。
  // 只统计"落在单元格区域上"的动作；无 range 的动作（如建表）不参与标记。
  const styleByRange = reviewMarkStyleForPlan(
    plan.actions.filter((action): action is typeof action & { sheet: string; range: string } =>
      'range' in action && typeof action.range === 'string' && typeof action.sheet === 'string'
    )
  );
  try {
    await Excel.run(async context => {
      const seen = new Set<string>();
      for (const action of plan.actions) {
        if (!('range' in action) || !action.range) continue;
        const key = JSON.stringify([action.sheet, action.range]);
        if (seen.has(key)) continue;
        seen.add(key);
        if (currentOfficeWorkbookIdentity() !== identity) throw new Error('标记目标工作簿已变化。');
        const style = styleByRange.get(`${action.sheet}\u0000${action.range}`) ?? 'fill+border';
        if (style === 'none') continue;
        const sheet = context.workbook.worksheets.getItem(action.sheet);
        sheet.load('id');
        await context.sync();
        if (currentOfficeWorkbookIdentity() !== identity) throw new Error('标记目标工作簿已变化。');
        const range = sheet.getRange(action.range);
        const entry = {sheet: action.sheet, range: action.range, id: '', sheetId: sheet.id};
        marks.entries.push(entry);
        excelReviewMarkRecords.save(marks);
        const rule = range.conditionalFormats.add('Custom');
        rule.custom.rule.formula = formula;

        /*
         * 醒目边框：两种样式都要。原来的绿色细边框在实机里像普通网格，用户看不见；
         * 换金黄色、加粗线型，与网格线区分开。条件格式边框只有 color/style 两态，
         * 没有 weight —— 醒目靠颜色 + `Continuous`，不靠不存在的属性。
         */
        if (style !== 'fill-only') for (const edge of ['EdgeTop', 'EdgeBottom', 'EdgeLeft', 'EdgeRight'] as const) {
          const border = rule.custom.format.borders.getItem(edge);
          border.color = REVIEW_MARK_COLORS.border;
          border.style = 'Continuous';
        }
        /*
         * 浅黄临时底色：只给**不修改填充**的区域。
         *
         * 底色写在**独立条件格式规则**的 `format.fill` 上，不是单元格 `format.fill` ——
         * 删除该规则时底色随标记一起消失，不覆盖业务填充、也不需要"先存旧底色再还原"。
         * 涉及填充变化的区域（setFill）只画边框，保证实际填充结果可见。
         */
        if (style === 'fill+border' || style === 'fill-only') {
          rule.custom.format.fill.color = REVIEW_MARK_COLORS.fill;
        }
        rule.load('id'); await context.sync();
        entry.id = rule.id;
        /*
         * **逐条落盘**：创建到第 N 条时失败，前 N-1 条必须留下可追踪的归属。
         * 只在整个循环结束后才写，部分成功就会变成没有任何记录的无主标记。
         */
        excelReviewMarkRecords.save(marks);
      }
    });
    marks.ready = true;
    if (marks.entries.length) excelReviewMarkRecords.save(marks);
    return marks;
  } catch (reason) {
    // Remove successfully registered marks, not other conditional-format rules.
    if (marks.entries.length) {
      try {
        await clearExcelResultMarks(marks);
      } catch {
        marks.ready = true;
        excelReviewMarkRecords.save(marks);
        /*
         * 清理也失败：**保留**持久记录，让下一次打开面板/开始新审阅时还能认领它们。
         * 这里不能"顺手把记录删掉"——那才是真正把标记变成无主。
         */
        throw new Error(`${reason instanceof Error ? reason.message : '标记创建失败'}；已创建的 ${marks.entries.length} 处标记暂未移除，可在下次打开时重试清理。`);
      }
    }
    throw reason;
  }
}

export async function clearExcelResultMarks(
  marks: ExcelResultMarks, isCurrent = () => true
): Promise<void> {
  const requireOwner = () => {
    if (!isCurrent() || currentOfficeWorkbookIdentity() !== marks.identity)
      throw new Error('请返回本次执行的工作簿，再清除审阅标记。');
  };
  requireOwner();
  if (!isReviewMarkFormula(marks.formula)) throw new Error('审阅标记归属公式无效。');
  await Excel.run(async context => {
    const inRecordedRange = async (entry: ExcelResultMarks['entries'][number]) => {
      requireOwner();
      const sheet = context.workbook.worksheets.getItem(entry.sheetId ?? entry.sheet);
      if (entry.sheetId) {
        sheet.load('id'); await context.sync();
        requireOwner();
        if (sheet.id !== entry.sheetId) throw new Error('原工作表身份已变化。');
      }
      const rules = sheet.getRange(entry.range).conditionalFormats;
      rules.load('items/id,items/type'); await context.sync();
      for (const rule of rules.items) if (rule.type === 'Custom') rule.custom.load('rule');
      await context.sync();
      return rules.items;
    };
    const ownedRule = async (entry: ExcelResultMarks['entries'][number]) => {
      const rules = await inRecordedRange(entry);
      let rule = rules.find(item => item.id === entry.id);
      if (!rule) {
        // A stale ID is not evidence that the mark disappeared. Claim only a unique,
        // exact per-review nonce in its recorded range, never by colour or prefix.
        const matches = rules.filter(item => item.type === 'Custom' && item.custom.rule.formula === marks.formula);
        if (matches.length > 1) throw new Error('审阅标记归属不唯一，保留规则等待核对。');
        rule = matches[0];
        if (!rule) return undefined;
      }
      if (rule.type !== 'Custom' || rule.custom.rule.formula !== marks.formula)
        throw new Error('审阅标记已被修改，未删除该规则。');
      return rule;
    };
    // Validate every recorded scope before removing any rule. A rule ID or
    // loaded proxy from one range must not collapse a handle in another range.
    for (const entry of marks.entries) await ownedRule(entry);
    // Deletion may change collection indexes/handles. Resolve each range again
    // after the preceding deletion is synced, including overlapping scopes.
    for (const entry of marks.entries) {
      requireOwner();
      const rule = await ownedRule(entry);
      requireOwner();
      if (rule) { rule.delete(); await context.sync(); }
    }
    for (const entry of marks.entries) {
      requireOwner();
      const remaining = await inRecordedRange(entry);
      if (remaining.some(rule => rule.type === 'Custom' && rule.custom.rule.formula === marks.formula))
        throw new Error('审阅颜色标记尚未移除，可重试清理；不会再次恢复单元格。');
    }
  });
  requireOwner();
  excelReviewMarkRecords.remove(marks);
  try {
    const legacy = readStored();
    if (legacy?.identity === marks.identity && legacy.formula === marks.formula) localStorage.removeItem(STORAGE_KEY);
  } catch { /* optional storage */ }
}
