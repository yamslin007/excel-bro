import { describe, expect, it } from "vitest";
import {
  buildExecutionReceiptProse,
  describeConcretePlanAction,
  formatReadablePlanTitle,
  mergeTurnActivityLogs,
  shouldSuppressDuplicatePlanText
} from "./executionReceiptView";

describe("executionReceiptView · 具体动作描述与回执分层", () => {
  it("将泛化编译器标题自动转译为具体工作表、单元格与写入值描述，并消除重复副标题", () => {
    const plan = {
      title: "按指定区域生成编辑计划",
      summary: "按指定区域生成编辑计划",
      actions: [{ type: "writeValues", sheet: "汇总表", range: "B1", values: [[222]] }]
    };
    const readable = formatReadablePlanTitle(plan);
    expect(readable.title).toBe("向「汇总表」B1 写入 222");
    expect(readable.summary).toBeNull();
    expect(shouldSuppressDuplicatePlanText("按指定区域生成编辑计划", plan)).toBe(true);
    expect(shouldSuppressDuplicatePlanText("向「汇总表」B1 写入 222", plan)).toBe(true);
    expect(shouldSuppressDuplicatePlanText("已为你准备如下补充说明", plan)).toBe(false);
  });

  it("支持多格常量、公式、清空、格式动作与多步批次标题生成", () => {
    expect(
      describeConcretePlanAction({
        type: "writeFormulas",
        sheet: "订单表",
        range: "D2",
        formulas: [["=SUM(B2:C2)"]]
      })
    ).toBe("向「订单表」D2 写入公式 =SUM(B2:C2)");

    expect(
      describeConcretePlanAction({
        type: "clearRange",
        sheet: "明细表",
        range: "A2:C10"
      })
    ).toBe("清空「明细表」A2:C10");

    expect(
      describeConcretePlanAction({
        type: "setFont",
        sheet: "汇总表",
        range: "A1:B1"
      })
    ).toBe("设置「汇总表」A1:B1 的格式");

    const batch = formatReadablePlanTitle({
      title: "按顺序写入指定常量",
      summary: "按顺序写入指定常量",
      actions: [
        { type: "writeValues", sheet: "汇总表", range: "B1", values: [[111]] },
        { type: "writeValues", sheet: "汇总表", range: "B2", values: [[222]] }
      ]
    });
    expect(batch.title).toBe("向「汇总表」B1 写入 111 等 2 步写入");
    expect(batch.summary).toBeNull();
  });

  it("自定义非泛化标题保持不变，仅当 summary 与 title 不同时保留 summary", () => {
    const custom = formatReadablePlanTitle({
      title: "按区域汇总订单金额",
      summary: "过滤退单后按华东/华南汇总到汇总表",
      actions: [{ type: "writeFormulas", sheet: "汇总表", range: "B2:B5", formulas: [["=SUM(A1:A4)"]] }]
    });
    expect(custom.title).toBe("按区域汇总订单金额");
    expect(custom.summary).toBe("过滤退单后按华东/华南汇总到汇总表");
  });

  it("buildExecutionReceiptProse：正常成功态 L0 零冗余免责声明，真实恢复限制保留 L0 显式提示", () => {
    const clean = buildExecutionReceiptProse({
      planTitle: "向「汇总表」B1 写入 222",
      actionCount: 1,
      verificationPhrase: "并通过独立验证",
      undoRangeCount: 1,
      postStateComplete: true,
      recoveryNotice: "已登记本次结果供审阅。",
      directResultNotice: "本次直接执行未生成副本。"
    });
    expect(clean.visibleWarning).toBeNull();
    expect(clean.auditDetail).toContain("已记录 1 项本次执行撤销数据，并已核对执行后状态。");
    expect(clean.auditDetail).toContain("已登记本次结果供审阅。");
    expect(clean.auditDetail).not.toContain("原始工作表没有被删除或清空");

    const limited = buildExecutionReceiptProse({
      planTitle: "同表汇总",
      actionCount: 2,
      verificationPhrase: "并通过独立验证",
      undoRangeCount: 2,
      postStateComplete: true,
      recoveryLimitation: "来源与写入目标同表；本次不承诺跨重启自动续跑。"
    });
    expect(limited.visibleWarning).toBe("来源与写入目标同表；本次不承诺跨重启自动续跑。");
  });

  it("mergeTurnActivityLogs：一问一卡合并规划与写入步骤耗时，不改动执行 operationId", () => {
    const merged = mergeTurnActivityLogs(
      {
        operationId: "turn-1",
        timelineStartedAt: 1000,
        totalMs: 41_200,
        steps: [
          { id: "intent", label: "理解需求" },
          { id: "plan", label: "生成方案" }
        ]
      },
      {
        operationId: "exec-1",
        timelineStartedAt: 42_200,
        totalMs: 170,
        steps: [
          { id: "write", label: "写入 B1" },
          { id: "verify", label: "回读核对" }
        ]
      }
    );
    expect(merged?.operationId).toBe("exec-1");
    expect(merged?.timelineStartedAt).toBe(1000);
    expect(merged?.totalMs).toBe(41_370);
    expect(merged?.steps.map((s) => s.id)).toEqual(["intent", "plan", "write", "verify"]);
  });
});
