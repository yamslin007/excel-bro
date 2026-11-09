import { describe, expect, it } from "vitest";
import { targetScopeNoticeView, targetScopePendingItem, type TargetScopeNoticeState } from "./targetScopeNotice";
import { composerPendingSummary } from "./composerPending";
import type { AuthorizedTarget } from "./authorizedTarget";

const target: AuthorizedTarget = { fileKey: "PRIVATE_FILE", name: "查询.xlsx", selected: ["a", "b"],
  sheets: [{ id: "a", name: "综合票房" }, { id: "b", name: "汇总表" }] };
const notice: TargetScopeNoticeState = { bound: target, current: target, reason: "confirmation_required", round: 1, taskKey: "conversation:original-message" };
describe("shared target scope attention", () => {
  it("unchanged selection asks where to read, without claiming changes", () => {
    const view = targetScopeNoticeView(notice);
    expect(view.label).toBe("读取范围待确认");
    expect(view.detail).toContain("将读取：查询.xlsx · 综合票房、汇总表");
    expect(view.detail).not.toContain("发生变化");
    expect(view.detail).not.toContain("PRIVATE_FILE");
  });
  it("keeps identity across polling, reordered selections and fresh host wrappers", () => {
    const key = targetScopePendingItem(notice).attentionKey;
    expect(targetScopePendingItem({ ...notice, round: 999, current: { ...target, selected: ["b", "a"], fileRef: {} } }).attentionKey).toBe(key);
    expect(targetScopePendingItem({ ...notice, taskKey: "conversation:next-message" }).attentionKey).not.toBe(key);
    expect(targetScopePendingItem({ ...notice, reason: "unavailable" }).attentionKey).not.toBe(key);
    expect(targetScopePendingItem({ ...notice, current: { ...target, fileKey: "OTHER_FILE" } }).attentionKey).not.toBe(key);
    expect(targetScopePendingItem({ ...notice, current: { ...target, selected: ["a"] } }).attentionKey).not.toBe(key);
    const weak = { ...notice, reason: "unavailable" as const, bound: { ...target, fileKey: null, fileRef: {} }, current: null };
    expect(targetScopePendingItem({ ...weak, bound: { ...weak.bound, fileRef: {} } }).attentionKey).toBe(targetScopePendingItem(weak).attentionKey);
  });
  it("names the actual changed sheet and distinguishes file changes", () => {
    const changed = { ...notice, reason: "scope_changed" as const, current: { ...target, selected: ["a"] } };
    expect(targetScopeNoticeView(changed).label).toBe("授权工作表已变化 · 汇总表");
    expect(targetScopeNoticeView(changed).detail).toContain("涉及工作表：汇总表");
    const file = { ...notice, reason: "file_changed" as const, current: { ...target, name: "另一簿.xlsx", fileKey: "OTHER" } };
    expect(targetScopeNoticeView(file).label).toContain("文件已变化 · 另一簿.xlsx");
    expect(targetScopeNoticeView(file).detail).toContain("从「查询.xlsx」切换为「另一簿.xlsx」");
  });
  it("keeps required scope attention in the collapsed summary ahead of passive status", () => {
    const summary = composerPendingSummary([{ id: "server", kind: "status", label: "服务状态" },
      { id: "history", kind: "notice", label: "历史存储" }, targetScopePendingItem(notice)]);
    expect(summary.labels[0]).toBe("读取范围待确认");
    expect(targetScopePendingItem(null).attentionKey).toBeUndefined();
  });
});
