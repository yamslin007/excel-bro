// @vitest-environment jsdom
import { cleanup, fireEvent, render, waitFor } from "@testing-library/react";
import { afterEach, describe, expect, it, vi } from "vitest";
import { TaskResumeComposer } from "./TaskResumeComposer";
import type { TaskResumeRecord } from "@excel-bro/core/taskResume";
afterEach(cleanup);
const record: TaskResumeRecord = { schemaVersion: 1, taskId: "original-task", phase: "awaiting_clarification",
 blocker: "network", resumability: "reauthorize", writeState: "unknown", originalPrompt: "原任务", confirmations: [],
 authorizationRevision: 1, createdAt: "2026-11-07", updatedAt: "2026-11-07" };
const props = { record, scopeLabel: "当前授权", originalScope: "原范围", reason: "宿主暂时无法读取来源区域", busy: false,
 resuming: false, canPickScope: true, onPickScope: vi.fn(), onResume: vi.fn(), onCancel: vi.fn() };
describe("原任务恢复输入区", () => {
 it("只展示原始原因、未知写入及有效动作，不把读取失败推断为选错表", () => {
  const view=render(<TaskResumeComposer {...props}/>);
  expect(view.container.textContent).toContain(props.reason);
  expect(view.container.textContent).toContain("写入状态未知");
  expect(view.queryByText("确认此范围并继续")).toBeNull();
  expect(view.container.querySelector("textarea")).toBeNull();
  expect(props.onResume).not.toHaveBeenCalled();
 });
 it("双击和未决异步操作只派发一次；取消和选表不复用继续回调", async () => {
  let done!:()=>void;const onResume=vi.fn(()=>new Promise<void>(resolve=>{done=resolve;})); const onCancel=vi.fn();
  const view=render(<TaskResumeComposer {...props} onResume={onResume} onCancel={onCancel}/>);
  const button=view.getByRole("button",{name:"核实范围并继续原任务"});
  fireEvent.click(button,{detail:1});fireEvent.click(button,{detail:2});fireEvent.click(button);
  expect(onResume).toHaveBeenCalledTimes(1);done();await waitFor(()=>expect(button.hasAttribute("disabled")).toBe(false));
  fireEvent.click(view.getByRole("button",{name:"取消任务"}));expect(onCancel).toHaveBeenCalledOnce();
 });
 it("点名缺少的原授权表，选表仍可用而不会继续",()=>{
  const onResume=vi.fn(); const view=render(<TaskResumeComposer {...props} missingSheets={["原目标表"]} onResume={onResume}/>);
  expect(view.getByRole("alert").textContent).toContain("原目标表");
  fireEvent.click(view.getByRole("button",{name:"核实范围并继续原任务"}));expect(onResume).not.toHaveBeenCalled();
  expect(view.getByRole("button",{name:"选择工作表"}).hasAttribute("disabled")).toBe(false);
 });
});

it("沿用双端 RecoveryComposer 的主次按钮与折叠详情，展开不派发恢复", () => {
 const onResume=vi.fn();const reason="宿主当前无法读取来源。诊断细节保持完整，不推断用户选错工作表。";
 const view=render(<TaskResumeComposer {...props} reason={reason} onResume={onResume}/>);
 const box=view.container.querySelector(".task-resume-composer")!;
 expect(box.classList.contains("recovery-composer")).toBe(true);
 expect(box.querySelectorAll(".recovery-composer-primary")).toHaveLength(1);
 expect(box.querySelectorAll(".recovery-composer-ghost")).toHaveLength(2);
 expect(box.querySelector(".clarification-recovery-actions")).toBeNull();
 const details=box.querySelector("details")!;expect(details.open).toBe(false);
 expect(box.querySelector('[data-task-write-state="unknown"]')?.closest("details")).toBeNull();
 expect(box.querySelector('[role="status"]')?.textContent).toBe("宿主当前无法读取来源");
 details.open=true;expect(details.textContent).toContain(reason);expect(onResume).not.toHaveBeenCalled();
 expect(box.querySelector(".recovery-composer-actions")?.parentElement).toBe(box);
});
