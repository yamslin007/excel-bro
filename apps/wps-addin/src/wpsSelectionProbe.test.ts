import {describe, it, expect} from "vitest";
import {
  WPS_SELECTION_PROBE_VERSION,
  WPS_INPUTBOX_TYPE_RANGE,
  probeWpsSelection,
  normalizeRangeAddress,
  loadSelectionLog,
  saveSelectionLog,
  type WpsSelectionExpectation
} from "./wpsSelectionProbe";
import type {WpsRange} from "./wpsHost";

const EXPECTED_VALUES = [[17.125], [-28.75], [309.5]];

function expectation(overrides: Partial<WpsSelectionExpectation> = {}): WpsSelectionExpectation {
  return {
    workbookName: "测试簿.xlsx",
    sheetName: "综合票房",
    address: "$B$2:$B$4",
    rows: 3,
    columns: 1,
    expectedValues: EXPECTED_VALUES,
    ...overrides
  };
}

/**
 * 构造一个带 Value2 getter spy 的 Range：记录 Value2 的访问次数，
 * 用于断言「归属核实失败时零尝试、正例恰好一次」。
 */
function makeRange(overrides: Partial<WpsRange & {Parent?: unknown}> = {}) {
  let valueReads = 0;
  const base: WpsRange & {Parent?: unknown} = {
    Address: "$B$2:$B$4",
    Rows: {Count: 3},
    Columns: {Count: 1},
    Parent: {Name: "综合票房", Parent: {Name: "测试簿.xlsx"}},
    ...overrides
  };
  let value = (overrides as {Value2?: unknown}).Value2 ?? EXPECTED_VALUES;
  const range: WpsRange & {Parent?: unknown} & {__valueReads: () => number} = {
    ...base,
    get Value2() {
      valueReads += 1;
      return value;
    },
    __valueReads: () => valueReads
  };
  return range;
}

describe("probeWpsSelection 归属核实（先于值读取）", () => {
  it("缺少 InputBox 时记为 host-unavailable，零读取", () => {
    const report = probeWpsSelection({Version: "12.0"}, "page-1", expectation());
    expect(report.outcome).toBe("host-unavailable");
    expect(report.range).toBeNull();
  });

  it("取消（返回 false）记为 canceled，零读取", () => {
    const report = probeWpsSelection({Version: "12.0", InputBox: () => false as unknown}, "page-1", expectation());
    expect(report.outcome).toBe("canceled");
    expect(report.canceled).toBe(true);
    expect(report.range).toBeNull();
  });

  it("返回标量（非对象非 false）记为 unexpected-return，零读取", () => {
    const report = probeWpsSelection({Version: "12.0", InputBox: () => 123}, "page-1", expectation());
    expect(report.outcome).toBe("unexpected-return");
    expect(report.range).toBeNull();
  });

  it("正例：归属核实通过后恰好读一次 Value2，逐格匹配", () => {
    let args: unknown[] = [];
    const range = makeRange();
    const report = probeWpsSelection({Version: "12.0", InputBox: (...a) => {args = a; return range;}}, "page-1", expectation());
    expect(report.outcome).toBe("returned-range");
    expect(report.range?.identityVerified).toBe(true);
    expect(report.range?.valueAttempts).toBe(1);
    expect(report.range?.valueSuccesses).toBe(1);
    expect(report.range?.valueShape).toEqual({rows: 3, columns: 1});
    expect(report.range?.matchResult).toBe("match");
    // getter spy：恰好一次。
    expect(range.__valueReads()).toBe(1);
    // 第 8 个参数是 Type=8。
    expect(args[7]).toBe(WPS_INPUTBOX_TYPE_RANGE);
  });

  it("错簿：拒绝且 Value2 getter 零尝试", () => {
    const range = makeRange({Parent: {Name: "综合票房", Parent: {Name: "另一个簿.xlsx"}}});
    const report = probeWpsSelection({Version: "12.0", InputBox: () => range}, "page-1", expectation());
    expect(report.outcome).toBe("rejected");
    expect(report.rejectReason).toBe("wrong-workbook");
    expect(report.range?.valueAttempts).toBe(0);
    expect(range.__valueReads()).toBe(0);
  });

  it("错表：拒绝且零尝试", () => {
    const range = makeRange({Parent: {Name: "汇总表", Parent: {Name: "测试簿.xlsx"}}});
    const report = probeWpsSelection({Version: "12.0", InputBox: () => range}, "page-1", expectation());
    expect(report.outcome).toBe("rejected");
    expect(report.rejectReason).toBe("wrong-sheet");
    expect(range.__valueReads()).toBe(0);
  });

  it("B2:B5 超范围：拒绝且零尝试", () => {
    const range = makeRange({Address: "$B$2:$B$5", Rows: {Count: 4}});
    const report = probeWpsSelection({Version: "12.0", InputBox: () => range}, "page-1", expectation());
    expect(report.outcome).toBe("rejected");
    expect(report.rejectReason).toBe("address-mismatch");
    expect(range.__valueReads()).toBe(0);
  });

  it("多选区：拒绝且零尝试", () => {
    const range = makeRange({Address: "$B$2:$B$4,$B$6:$B$8"});
    const report = probeWpsSelection({Version: "12.0", InputBox: () => range}, "page-1", expectation());
    expect(report.outcome).toBe("rejected");
    expect(report.rejectReason).toBe("multi-area");
    expect(range.__valueReads()).toBe(0);
  });

  it("归属不可核实（缺表名）：拒绝且零尝试", () => {
    const range = makeRange({Parent: {Parent: {Name: "测试簿.xlsx"}}}); // 无 Name
    const report = probeWpsSelection({Version: "12.0", InputBox: () => range}, "page-1", expectation());
    expect(report.outcome).toBe("rejected");
    expect(report.rejectReason).toBe("identity-unresolvable");
    expect(range.__valueReads()).toBe(0);
  });

  it("正例但值不匹配：matchResult=mismatch（不泄露原始值）", () => {
    const range = makeRange({Value2: [[999], [-28.75], [309.5]]});
    const report = probeWpsSelection({Version: "12.0", InputBox: () => range}, "page-1", expectation());
    expect(report.outcome).toBe("returned-range");
    expect(report.range?.matchResult).toBe("mismatch");
    expect(report.range?.valueAttempts).toBe(1);
    expect(range.__valueReads()).toBe(1);
    // 报告不含原始值：JSON 里不应出现 999。
    expect(JSON.stringify(report)).not.toContain("999");
  });

  it("Value2 抛异常：attempts=1、successes=0，matchResult=unreadable", () => {
    let reads = 0;
    const range: WpsRange & {Parent?: unknown} & {__reads: () => number} = {
      Address: "$B$2:$B$4", Rows: {Count: 3}, Columns: {Count: 1},
      Parent: {Name: "综合票房", Parent: {Name: "测试簿.xlsx"}},
      get Value2() { reads += 1; throw new Error("boom"); },
      __reads: () => reads
    };
    const report = probeWpsSelection({Version: "12.0", InputBox: () => range}, "page-1", expectation());
    expect(report.outcome).toBe("returned-range");
    expect(report.range?.valueAttempts).toBe(1);
    expect(report.range?.valueSuccesses).toBe(0);
    expect(report.range?.matchResult).toBe("unreadable");
    expect(range.__reads()).toBe(1);
  });
});

describe("normalizeRangeAddress", () => {
  it("去掉 $ 与空白、大写、去工作表前缀", () => {
    expect(normalizeRangeAddress("综合票房!$B$2:$B$4")).toBe("B2:B4");
    expect(normalizeRangeAddress("$b$2 : $b$4")).toBe("B2:B4");
    expect(normalizeRangeAddress("B2:B4")).toBe("B2:B4");
  });
  it("非法地址返回 null", () => {
    expect(normalizeRangeAddress(null)).toBeNull();
    expect(normalizeRangeAddress("乱码")).toBeNull();
    expect(normalizeRangeAddress("$B$2")).toBeNull(); // 单格不是区域
  });
});

describe("selection log 按窗格实例分片", () => {
  const mem = new Map<string, string>();
  const storage = {
    getItem: (k: string) => (mem.has(k) ? mem.get(k)! : null),
    setItem: (k: string, v: string) => void mem.set(k, v)
  };

  it("双页面交错：A 写、B 写、A 再读，双方原记录都在", () => {
    const a1 = probeWpsSelection({Version: "12.0", InputBox: () => false}, "page-A", expectation());
    const b1 = probeWpsSelection({Version: "12.0", InputBox: () => makeRange()}, "page-B", expectation());
    expect(saveSelectionLog(storage, "page-A", [a1])).toBe(true);
    expect(saveSelectionLog(storage, "page-B", [b1])).toBe(true);
    // A 再写一条，读回 A 时两条都在；B 的记录不被 A 的写入覆盖。
    const a2 = probeWpsSelection({Version: "12.0", InputBox: () => makeRange()}, "page-A", expectation());
    expect(saveSelectionLog(storage, "page-A", [a1, a2])).toBe(true);
    const aLog = loadSelectionLog(storage, "page-A");
    const bLog = loadSelectionLog(storage, "page-B");
    expect(aLog).toHaveLength(2);
    expect(aLog[0].outcome).toBe("canceled");
    expect(aLog[1].outcome).toBe("returned-range");
    expect(bLog).toHaveLength(1);
    expect(bLog[0].outcome).toBe("returned-range");
  });

  it("无 storage 时读回为空、保存返回 false", () => {
    expect(loadSelectionLog(undefined, "page")).toEqual([]);
    expect(saveSelectionLog(undefined, "page", [])).toBe(false);
  });
});

describe("WPS_SELECTION_PROBE_VERSION", () => {
  it("版本已升级到 v4（持久逐次记录与读取前停点）", () => {
    expect(WPS_SELECTION_PROBE_VERSION).toBe("selection-inputbox-20261110-v4");
  });
});
