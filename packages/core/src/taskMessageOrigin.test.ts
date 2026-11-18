import { describe, expect, it } from "vitest";
import { originRequestText, restoredMessageOrigin, taskMessageOrigin } from "./taskMessageOrigin";

describe("local task history attribution", () => {
  it("resolves the exact user request even with several tasks in one workbook", () => {
    const messages = [{ id: "m1", role: "user", text: "第一项" }, { id: "m2", role: "user", text: "第二项" }];
    const origin = taskMessageOrigin("A.xlsx", "turn-2", "m2");
    expect(originRequestText(origin, messages)).toBe("第二项");
    expect(originRequestText(origin, messages.slice(0, 1))).toBeUndefined();
  });

  it("restores only evidence on the message, allowing partial or unknown legacy origins", () => {
    const notice = { role: "system", text: "任务停止" };
    expect(restoredMessageOrigin(notice)).toBeNull();
    expect(restoredMessageOrigin({ ...notice, officeExecutionId: "execution-2" }))
      .toEqual({ workbookName: null, taskId: "execution-2", restored: true });
    expect(restoredMessageOrigin({ ...notice, localResultBinding: { workbookName: "A.xlsx", taskId: "turn-2" } }))
      .toEqual({ workbookName: "A.xlsx", taskId: "turn-2", restored: true });
  });

  it("retains neither full paths nor credential-shaped identifiers", () => {
    const secret = "sk-example123456789";
    const origin = taskMessageOrigin("C:\\private\\A.xlsx", secret, secret);
    expect(origin).toEqual({ workbookName: "A.xlsx", taskId: null });
    expect(taskMessageOrigin("A.xlsx", "task-123").taskId).toBe("task-123");
  });
});
