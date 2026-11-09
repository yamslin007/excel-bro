// @vitest-environment jsdom
import { cleanup, fireEvent, render } from "@testing-library/react";
import { afterEach, describe, expect, it } from "vitest";
import { ComposerPendingBar } from "./ComposerPendingBar";
import type { ComposerPendingItem } from "@excel-bro/core/composerPending";
import { targetScopePendingItem, type TargetScopeNoticeState } from "@excel-bro/core/targetScopeNotice";

afterEach(cleanup);

const statusItems: ComposerPendingItem[] = [
  { id: "a", label: "授权范围待确认", kind: "status" },
  { id: "b", label: "恢复核对", kind: "recovery" }
];

describe("底部常驻事项栏（整个输入容器上方）", () => {
  it("没有事项时整块不渲染，不占底部高度", () => {
    const { container } = render(
      <ComposerPendingBar items={[]}><p>不该出现</p></ComposerPendingBar>
    );
    expect(container.querySelector(".composer-pending")).toBeNull();
    expect(container.textContent).toBe("");
  });

  it("默认只给一行紧凑摘要，详细内容仍在 DOM 里可展开", () => {
    const { container } = render(
      <ComposerPendingBar items={statusItems}>
        <p data-testid="detail">恢复核对详情</p>
      </ComposerPendingBar>
    );
    const pending = container.querySelector<HTMLElement>(".composer-pending")!;
    expect(pending.getAttribute("data-pending-count")).toBe("2");
    expect(pending.getAttribute("data-pending-open")).toBe("false");
    expect(pending.querySelector(".composer-pending-text")?.textContent).toContain("待处理 2 项");
    expect(pending.querySelector(".composer-pending-text")?.textContent).toContain("恢复核对");
    // 收起不等于删除：详细内容仍在 DOM，点开就能用。
    expect(pending.querySelector('[data-testid="detail"]')).not.toBeNull();
  });

  it("点摘要可展开，再点可收起", () => {
    const { container } = render(
      <ComposerPendingBar items={statusItems}><p>详情</p></ComposerPendingBar>
    );
    const summary = container.querySelector<HTMLElement>(".composer-pending-summary")!;
    const pending = container.querySelector<HTMLElement>(".composer-pending")!;
    fireEvent.click(summary);
    expect(pending.getAttribute("data-pending-open")).toBe("true");
    fireEvent.click(summary);
    expect(pending.getAttribute("data-pending-open")).toBe("false");
  });

  it("需要用户做决定的事项默认展开，不把主入口藏起来", () => {
    const { container } = render(
      <ComposerPendingBar items={[
        { id: "d", label: "待审阅决定", kind: "decision" },
        ...statusItems
      ]}>
        <button type="button">确认全部变更</button>
      </ComposerPendingBar>
    );
    expect(container.querySelector(".composer-pending")?.getAttribute("data-pending-open")).toBe("true");
    expect(container.textContent).toContain("确认全部变更");
  });
});

it("opens a newly checked failure once and respects manual collapse on stable rerenders", () => {
  const initial: ComposerPendingItem[]=[{id:"r",label:"恢复核对",kind:"recovery"}];
  const failed: ComposerPendingItem[]=[{id:"r",label:"来源已变化 · 剩余步骤已停止",kind:"recovery",attentionKey:"execution:source_changed"}];
  const view=render(<ComposerPendingBar items={initial}><p>详情</p></ComposerPendingBar>);
  view.rerender(<ComposerPendingBar items={failed}><p>来源已变化</p></ComposerPendingBar>);
  const panel=view.container.querySelector(".composer-pending")!;
  expect(panel.getAttribute("data-pending-open")).toBe("true");
  fireEvent.click(view.container.querySelector("summary")!);
  view.rerender(<ComposerPendingBar items={[...failed]}><p>来源已变化</p></ComposerPendingBar>);
  expect(panel.getAttribute("data-pending-open")).toBe("false");
  expect(view.container.querySelector("summary")?.textContent).toContain("来源已变化 · 剩余步骤已停止");
});

it("scope attention opens once without focusing or submitting the retained draft; changed facts reopen", () => {
  const target = { fileKey: "file:one", name: "测试.xlsx", selected: ["1"], sheets: [{ id: "1", name: "综合票房" }] };
  const notice: TargetScopeNoticeState = { bound: target, current: target, reason: "confirmation_required", round: 1, taskKey: "task:1" };
  const service: ComposerPendingItem = { id: "service", kind: "status", label: "服务状态" };
  function UI({ shown, status = false }: { shown: TargetScopeNoticeState | null; status?: boolean }) {
    return <><ComposerPendingBar items={[...(shown ? [targetScopePendingItem(shown)] : []), ...(status ? [service] : [])]}>
      <button>确认范围并继续</button>
    </ComposerPendingBar><textarea defaultValue="保留的输入草稿" /></>;
  }
  const view = render(<UI shown={null} status />);
  const draft = view.container.querySelector("textarea")!;
  draft.focus();
  view.rerender(<UI shown={notice} status />);
  const details = view.container.querySelector("details")!;
  expect(details.open).toBe(true);
  expect(document.activeElement).toBe(draft);
  expect(draft.value).toBe("保留的输入草稿");
  fireEvent.click(view.container.querySelector("summary")!);
  for (let round = 2; round < 8; round++) view.rerender(<UI shown={{ ...notice, round }} status={round % 2 === 0} />);
  expect(details.open).toBe(false);
  expect(view.container.querySelector("summary")?.textContent).toContain("读取范围待确认");
  // Temporary removal / service-only rerender must not reset the user's choice.
  view.rerender(<UI shown={null} status />);
  view.rerender(<UI shown={notice} />);
  expect(details.open).toBe(false);
  for (const changed of [
    { ...notice, taskKey: "task:2" },
    { ...notice, reason: "file_changed" as const, current: { ...target, fileKey: "file:two", name: "新簿.xlsx" } },
    { ...notice, reason: "scope_changed" as const, current: { ...target, selected: [] } }
  ]) {
    view.rerender(<UI shown={changed} />);
    expect(details.open).toBe(true);
    fireEvent.click(view.container.querySelector("summary")!);
  }
  view.rerender(<UI shown={{ ...notice, taskKey: "task:resolved" }} status />);
  expect(details.open).toBe(true);
  view.rerender(<UI shown={null} status />);
  expect(details.open).toBe(false);
});
