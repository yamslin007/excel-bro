// @vitest-environment jsdom
import { cleanup, fireEvent, render } from "@testing-library/react";
import { afterEach, describe, expect, it, vi } from "vitest";
import { QueuedSupplementBar } from "./QueuedSupplementBar";

afterEach(cleanup);

describe("QueuedSupplementBar", () => {
  it("空闲且无待补充时不占位", () => {
    const { container } = render(
      <QueuedSupplementBar
        queued={null}
        typingWhileRunning={false}
        onEdit={vi.fn()}
        onWithdraw={vi.fn()}
      />
    );
    expect(container.firstChild).toBeNull();
  });

  it("运行中正在输入时展示不中断提示，消除误打断焦虑", () => {
    const { container } = render(
      <QueuedSupplementBar
        queued={null}
        typingWhileRunning
        onEdit={vi.fn()}
        onWithdraw={vi.fn()}
      />
    );
    expect(container.querySelector(".queued-supplement-bar.is-typing-guide")).not.toBeNull();
    expect(container.textContent).toContain("当前任务不中断，跑完后自动补充执行");
  });

  it("已入列时展示待补充内容与编辑/撤回动作，挂起时进入 held 状态并说明原因", () => {
    const onEdit = vi.fn();
    const onWithdraw = vi.fn();
    const queued = {
      id: "qs-1",
      text: "顺便排除退款订单",
      conversationId: "conv-1",
      scopeSignature: "workbook:sheet-1",
      createdAt: 1000
    };
    const { container, getByRole, rerender } = render(
      <QueuedSupplementBar
        queued={queued}
        onEdit={onEdit}
        onWithdraw={onWithdraw}
      />
    );

    const bar = container.querySelector(".queued-supplement-bar");
    expect(bar?.getAttribute("data-state")).toBe("queued");
    expect(container.textContent).toContain("待补充");
    expect(container.textContent).toContain("顺便排除退款订单");

    fireEvent.click(getByRole("button", { name: "编辑" }));
    expect(onEdit).toHaveBeenCalledTimes(1);
    fireEvent.click(getByRole("button", { name: "撤回" }));
    expect(onWithdraw).toHaveBeenCalledTimes(1);

    rerender(
      <QueuedSupplementBar
        queued={queued}
        holdHint="请先确认或放弃上方变更，再发送此补充"
        onEdit={onEdit}
        onWithdraw={onWithdraw}
      />
    );
    expect(container.querySelector(".queued-supplement-bar")?.getAttribute("data-state")).toBe("held");
    expect(container.textContent).toContain("请先确认或放弃上方变更，再发送此补充");
  });
});
