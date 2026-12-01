/**
 * 本地查询结果卡（LocalResultCard）的自适应布局与拷贝语义 —— Excel / WPS 共用纯函数。
 *
 * 安全边界：
 * - 分类判据仅依赖行/列结构，不改变 `resultRef` 本机回环拉取协议；
 * - 告警（`warnings` / `incomplete` / `truncation`）永远保持 L0 显式可见，不参与任何折叠。
 */

export type LocalResultDisplayMode = "empty" | "scalar" | "kpi_strip" | "table";

const GENERIC_RESULT_TITLES: ReadonlySet<string> = new Set([
  "",
  "本地查询结果",
  "查询结果",
  "汇总结果",
  "计算结果"
]);

export function hasNonEmptyResultCell(
  rows: readonly (readonly unknown[])[] | undefined
): boolean {
  if (!rows || rows.length === 0) return false;
  return rows.some((row) =>
    row.some((cell) => cell !== null && cell !== undefined && String(cell).trim() !== "")
  );
}

/**
 * 根据查询结果维度选择视觉形态：
 * - `0 行`（或 `0 列`，或已加载但所有单元格全为空/null）→ `empty`（空结果直出说明态：不渲染空表头、不展示无用复制按钮、不折叠模型解释）；
 * - `1 × 1` → `scalar`（大字号等宽主指标态，消去多余表格线框）；
 * - `1 × 2..4` → `kpi_strip`（单行多指标并排卡片组，免横向滚动）；
 * - 其余 → `table`（极简细横线数据表）。
 */
export function classifyLocalResultDisplay(shape: {
  rowCount: number;
  columnCount: number;
  rows?: readonly (readonly unknown[])[];
}): LocalResultDisplayMode {
  if (shape.rowCount <= 0 || shape.columnCount <= 0) {
    return "empty";
  }
  if (shape.rows !== undefined && !hasNonEmptyResultCell(shape.rows)) {
    return "empty";
  }
  if (shape.rowCount === 1 && shape.columnCount === 1) {
    return "scalar";
  }
  if (shape.rowCount === 1 && shape.columnCount >= 2 && shape.columnCount <= 4) {
    return "kpi_strip";
  }
  return "table";
}

/**
 * 非标量结果卡的简洁抬头：剥离「本地查询结果」这类无信息量的系统官僚词，
 * 优先使用真实业务标题或来源工作表名。
 */
export function resolveResultContextHeading(
  title: string,
  sourceSheets: readonly string[]
): string {
  const cleanTitle = title.trim();
  const hasSpecificTitle = Boolean(cleanTitle) && !GENERIC_RESULT_TITLES.has(cleanTitle);
  const sheetText = sourceSheets.map((s) => s.trim()).filter(Boolean).join("、");
  if (hasSpecificTitle && sheetText) {
    return cleanTitle.includes(sheetText) ? cleanTitle : `${sheetText} · ${cleanTitle}`;
  }
  if (hasSpecificTitle) return cleanTitle;
  if (sheetText) return sheetText;
  return "查询结果";
}

/**
 * `1 × 1` 标量态的主标题去重：
 * 当卡片标题是泛化词（如「本地查询结果」）且列名具体（如「合计」）时直接采用列名；
 * 两者具体且不同时拼为「标题 · 列名」，相同时只印一次。
 */
export function resolveScalarMetricHeading(title: string, header: unknown): string {
  const cleanTitle = title.trim();
  const cleanHeader = header == null ? "" : String(header).trim();
  if (!cleanHeader) return cleanTitle || "查询结果";
  if (GENERIC_RESULT_TITLES.has(cleanTitle) || cleanTitle === cleanHeader) {
    return cleanHeader;
  }
  return `${cleanTitle} · ${cleanHeader}`;
}

/**
 * 判断单元格值是否应采用等宽数字右对齐（`tabular-nums`）。
 */
export function isNumericResultCell(value: unknown): boolean {
  if (typeof value === "number") return Number.isFinite(value);
  if (typeof value !== "string") return false;
  const trimmed = value.trim();
  if (!trimmed) return false;
  return /^[-+]?(?:\d+|\d{1,3}(?:,\d{3})+)(?:\.\d+)?%?$/.test(trimmed);
}

/**
 * 生成一键复制文本：
 * - `scalar`：只复制纯净标量值本身（方便直接粘贴回单元格参与后续运算）；
 * - 其余：生成标准 TSV（表头 + 数据行），可直接粘贴进 Excel / WPS 区域。
 */
export function formatLocalResultClipboardText(input: {
  mode: LocalResultDisplayMode;
  headers: readonly unknown[];
  rows: readonly (readonly unknown[])[];
}): string {
  const sanitize = (cell: unknown): string =>
    cell == null ? "" : String(cell).replace(/\r?\n/g, " ").replace(/\t/g, " ");
  if (input.mode === "scalar" && input.rows.length === 1 && input.rows[0]?.length === 1) {
    return sanitize(input.rows[0][0]);
  }
  const lines: string[] = [];
  if (input.headers.length > 0) {
    lines.push(input.headers.map(sanitize).join("\t"));
  }
  for (const row of input.rows) {
    lines.push(row.map(sanitize).join("\t"));
  }
  return lines.join("\n");
}
