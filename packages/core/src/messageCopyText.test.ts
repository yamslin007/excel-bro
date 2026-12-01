import { describe, expect, it } from "vitest";
import { formatMessageCopyText } from "./messageCopyText";

describe("formatMessageCopyText", () => {
  it("returns empty string for empty loading placeholder", () => {
    expect(
      formatMessageCopyText({
        text: "",
        activity: { summary: "", steps: [] }
      })
    ).toBe("");
  });

  it("extracts readable text from clarification cards even when message text is empty", () => {
    const copied = formatMessageCopyText({
      text: "",
      clarification: {
        summary: "需要确认计算列",
        question: "「会员表」B 列表头为「会员」，是否改按 C 列统计？",
        reason: "B 列为文本属性且 C 列为数值列。",
        status: "pending",
        options: [
          { label: "改按 C 列统计", description: "对「会员表」C 列求和。" },
          { label: "仍按 B 列", description: "确认按 B 列继续。" }
        ]
      }
    });

    expect(copied).toContain("需要确认计算列");
    expect(copied).toContain("「会员表」B 列表头为「会员」，是否改按 C 列统计？");
    expect(copied).toContain("1. 改按 C 列统计：对「会员表」C 列求和。");
    expect(copied).toContain("2. 仍按 B 列：确认按 B 列继续。");
  });

  it("includes resolved selection and deduplicates repeated title text", () => {
    const copied = formatMessageCopyText({
      text: "已完成汇总计算",
      localResult: {
        title: "已完成汇总计算",
        sourceSheets: ["订单表"],
        warnings: ["跳过 1 条空白金额"]
      },
      clarification: {
        question: "请选择分组字段",
        status: "resolved",
        resolvedLabel: "按会员等级"
      }
    });

    expect(copied.match(/已完成汇总计算/g)?.length).toBe(1);
    expect(copied).toContain("来源：订单表");
    expect(copied).toContain("跳过 1 条空白金额");
    expect(copied).toContain("已选择：按会员等级");
  });

  it("formats verification receipts, planning pause cards, stale-source warnings and step-only cards", () => {
    expect(
      formatMessageCopyText({
        suppressText: true,
        text: "重复标题",
        plan: { title: "写入汇总结果", summary: "共 2 步写入" },
        verification: { title: "全部写入已验证", summary: "2/2 项符合预期", targets: ["汇总表!B2:B4"] }
      })
    ).toBe("写入汇总结果\n共 2 步写入\n全部写入已验证\n2/2 项符合预期\n涉及目标：汇总表!B2:B4");

    expect(
      formatMessageCopyText({
        staleSourceConfirm: { bakedActionCount: 3 }
      })
    ).toContain("这份计划里有 3 处写入使用了预览时计算的固定值");

    expect(
      formatMessageCopyText({
        planningResume: {
          heading: "模型连接中断，进度已保存",
          reason: "请求超时",
          detail: "请核对任务状态后继续"
        },
        errorDetail: "HTTP 504"
      })
    ).toBe("模型连接中断，进度已保存\n请求超时\n请核对任务状态后继续\nHTTP 504");

    expect(
      formatMessageCopyText({
        activity: {
          steps: [
            { label: "理解需求", detail: "已定位订单表" },
            { label: "本地汇总", detail: "完成" }
          ]
        }
      })
    ).toBe("理解需求：已定位订单表\n本地汇总：完成");
  });

  it("formats tabular resultContext previews", () => {
    const copied = formatMessageCopyText({
      resultContext: {
        title: "会员消费排名",
        sourceSheets: ["订单表"],
        headers: ["等级", "总额"],
        rows: [
          ["金卡", 800],
          ["银卡", 200]
        ]
      }
    });
    expect(copied).toBe("会员消费排名 · 来源：订单表\n等级\t总额\n金卡\t800\n银卡\t200");
  });
});
