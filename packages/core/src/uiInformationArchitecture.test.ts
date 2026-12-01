import { describe, expect, it } from "vitest";
import { buildRangeChangeReview } from "./changeReview";
import { clarificationMessageSurfaceMode } from "./clarificationSurfaceMode";
import {
  buildCompactExecutionChangeHeadline,
  shouldAutoExpandExecutionReceiptDetails
} from "./executionReceiptView";
import {
  classifyLocalResultDisplay,
  formatLocalResultClipboardText,
  isNumericResultCell,
  resolveResultContextHeading,
  resolveScalarMetricHeading
} from "./localResultLayout";
import {
  decideQueuedSupplementDispatch,
  enqueueSupplement,
  pullSupplementIntoDraft
} from "./queuedSupplement";
import {
  liveDeterminateProgress,
  liveProcessActivityTone,
  shouldAutoExpandStepAudit,
  stepHasAuditDetails
} from "./processStepView";

describe("processStepView · 执行中双色语义与三级披露", () => {
  it("区分只读分析期（analyzing）与备份/写入/回读期（writing）", () => {
    expect(
      liveProcessActivityTone([
        { label: "理解需求", phase: "intent", status: "completed" },
        { label: "读取范围", phase: "planning", status: "progress" }
      ])
    ).toBe("analyzing");

    expect(
      liveProcessActivityTone([
        { label: "生成方案", phase: "planning", status: "completed" },
        { label: "捕获写前快照", phase: "backup", status: "progress" }
      ])
    ).toBe("writing");

    expect(
      liveProcessActivityTone([
        { label: "执行写入", phase: "executing", status: "completed" },
        { label: "回读核对", phase: "verifying", status: "progress" }
      ])
    ).toBe("writing");
  });

  it("只为当前未结束且带正分母的步骤提取 2px 线性进度丝比例，不编造百分比", () => {
    expect(
      liveDeterminateProgress([
        { status: "completed", current: 5, total: 5, unit: "actions" },
        { status: "progress", current: null, total: null }
      ])
    ).toBeNull();

    expect(
      liveDeterminateProgress([
        { status: "progress", current: 4, total: 5, unit: "actions" }
      ])
    ).toEqual({ current: 4, total: 5, ratio: 0.8, unit: "actions" });
  });

  it("L2 审计材料在正常步默认收起，但在 failed / warning 步强制默认展开", () => {
    expect(stepHasAuditDetails({ toolName: null, actionType: null, detail: null, trace: null })).toBe(false);
    expect(stepHasAuditDetails({ toolName: "query_table" })).toBe(true);
    expect(shouldAutoExpandStepAudit("completed")).toBe(false);
    expect(shouldAutoExpandStepAudit("progress")).toBe(false);
    expect(shouldAutoExpandStepAudit("failed")).toBe(true);
    expect(shouldAutoExpandStepAudit("warning")).toBe(true);
  });
});

describe("localResultLayout · 查询结果四态自适应与拷贝", () => {
  it("按维度区分 0行空结果、1×1 标量主指标、1×2..4 指标组与多行紧凑表", () => {
    expect(classifyLocalResultDisplay({ rowCount: 0, columnCount: 1 })).toBe("empty");
    expect(classifyLocalResultDisplay({ rowCount: 0, columnCount: 0 })).toBe("empty");
    expect(classifyLocalResultDisplay({ rowCount: 1, columnCount: 1 })).toBe("scalar");
    expect(classifyLocalResultDisplay({ rowCount: 1, columnCount: 3 })).toBe("kpi_strip");
    expect(classifyLocalResultDisplay({ rowCount: 1, columnCount: 5 })).toBe("table");
    expect(classifyLocalResultDisplay({ rowCount: 8, columnCount: 2 })).toBe("table");

    expect(resolveResultContextHeading("本地查询结果", ["汇总表"])).toBe("汇总表");
    expect(resolveResultContextHeading("按等级统计", ["会员表"])).toBe("会员表 · 按等级统计");
  });

  it("标量主标题消除泛化抬头重复，并复制纯净数值", () => {
    expect(resolveScalarMetricHeading("本地查询结果", "合计")).toBe("合计");
    expect(resolveScalarMetricHeading("华东区汇总", "销售额")).toBe("华东区汇总 · 销售额");
    expect(resolveScalarMetricHeading("合计", "合计")).toBe("合计");

    expect(
      formatLocalResultClipboardText({
        mode: "scalar",
        headers: ["合计"],
        rows: [[405]]
      })
    ).toBe("405");

    expect(
      formatLocalResultClipboardText({
        mode: "table",
        headers: ["部门", "金额"],
        rows: [
          ["甲", 138],
          ["乙", 267]
        ]
      })
    ).toBe("部门\t金额\n甲\t138\n乙\t267");
  });

  it("数值单元格识别支持数字、千分位与百分比", () => {
    expect(isNumericResultCell(405)).toBe(true);
    expect(isNumericResultCell("-1,234.50")).toBe(true);
    expect(isNumericResultCell("98.5%")).toBe(true);
    expect(isNumericResultCell("样本甲")).toBe(false);
  });
});

describe("executionReceiptView · 写入四合一回执诚实性与自适应展开", () => {
  const snap = (v: unknown) => ({ values: [[v]] as never, formulas: [[null]] as never, valuesCaptured: true });

  it("全部 applied 时输出单行区域与真实改动格数，默认收起明细", () => {
    const r = buildRangeChangeReview({
      sheet: "汇总",
      range: "B2",
      phase: "actual",
      status: "applied",
      before: snap(10),
      after: snap(20)
    });
    const head = buildCompactExecutionChangeHeadline([r]);
    expect(head.locationLine).toBe("汇总!B2 · 改动 1 格");
    expect(head.allRegionsVerified).toBe(true);
    expect(head.locationLine).not.toContain("20");
    expect(shouldAutoExpandExecutionReceiptDetails({ tone: "verified", reviews: [r] })).toBe(false);
  });

  it("任何未核对区域、部分验证或冲突均不计入成功格数，且强制自动展开明细", () => {
    const bad = buildRangeChangeReview({
      sheet: "汇总",
      range: "B3",
      phase: "actual",
      status: "readback_failed",
      before: snap(10),
      after: { values: [[null]] as never, formulas: [[null]] as never, valuesCaptured: false }
    });
    const head = buildCompactExecutionChangeHeadline([bad]);
    expect(head.allRegionsVerified).toBe(false);
    expect(head.verifiedChangedCells).toBe(0);
    expect(head.locationLine).toContain("含未核对区域");
    expect(shouldAutoExpandExecutionReceiptDetails({ tone: "verified", reviews: [bad] })).toBe(true);
    expect(shouldAutoExpandExecutionReceiptDetails({ tone: "executed_unverified", reviews: [] })).toBe(true);
    expect(shouldAutoExpandExecutionReceiptDetails({ tone: "verified", reviewStatus: "conflict" })).toBe(true);
  });
});

describe("clarificationSurfaceMode · 澄清活跃期单处作答与历史归档", () => {
  it("仅当底部作答坞接管且非本地列映射时收束为单行锚点，其余完整展示", () => {
    expect(
      clarificationMessageSurfaceMode({ status: "pending", activeInComposer: true, hasLocalMapping: false })
    ).toBe("active_anchor");
    expect(
      clarificationMessageSurfaceMode({ status: "pending", activeInComposer: true, hasLocalMapping: true })
    ).toBe("inline_interactive");
    expect(
      clarificationMessageSurfaceMode({ status: "resolved", activeInComposer: false })
    ).toBe("full_card");
  });
});

describe("queuedSupplement · 运行中补充队列与安全边界复核", () => {
  it("连续补充自动以中文分号合并，编辑取回不丢草稿", () => {
    const q1 = enqueueSupplement(null, {
      text: "按人数降序排",
      conversationId: "c1",
      scopeSignature: "workbook:selected"
    });
    const q2 = enqueueSupplement(q1, {
      text: "只看前 3 类",
      conversationId: "c1",
      scopeSignature: "workbook:selected"
    });
    expect(q2?.text).toBe("按人数降序排；只看前 3 类");

    const pulled = pullSupplementIntoDraft(q2, "");
    expect(pulled).toEqual({ nextDraft: "按人数降序排；只看前 3 类", nextQueued: null });
  });

  it("前序只读完成后自动派发，但在写入待审阅、澄清、停止或换簿时安全挂起", () => {
    const queued = enqueueSupplement(null, {
      text: "再算平均数",
      conversationId: "c1",
      scopeSignature: "workbook:selected"
    })!;
    const base = {
      queued,
      taskRunning: false,
      currentConversationId: "c1",
      currentScopeSignature: "workbook:selected",
      targetSame: true,
      awaitingReview: false,
      awaitingClarification: false,
      awaitingRecovery: false,
      lastTurnStoppedOrFailed: false
    };

    expect(decideQueuedSupplementDispatch({ ...base, taskRunning: true })).toEqual({ action: "wait" });
    expect(decideQueuedSupplementDispatch(base)).toEqual({ action: "dispatch", text: "再算平均数" });
    expect(decideQueuedSupplementDispatch({ ...base, awaitingReview: true }).action).toBe("hold_for_review");
    expect(decideQueuedSupplementDispatch({ ...base, targetSame: false }).action).toBe("hold_scope_changed");
    expect(decideQueuedSupplementDispatch({ ...base, awaitingClarification: true }).action).toBe("hold_blocked");
    expect(decideQueuedSupplementDispatch({ ...base, lastTurnStoppedOrFailed: true }).action).toBe("hold_blocked");
  });
});
