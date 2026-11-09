import { describe, it, expect } from "vitest";
import { executionRecoveryActions, executionRecoveryNote, executionRecoveryResumeVerdict, recoveryBlockSummary, recoveryCanRecheck } from "./executionRecoveryView";
describe("structured recovery blockage", () => {
  it("source changes remain blocked, summarized and do not offer ineffective retry", () => {
    const verdict=executionRecoveryResumeVerdict(1,{state:"refused",reason:"changed",blockReason:"source_changed"});
    expect(recoveryBlockSummary(verdict)).toBe("来源已变化 · 剩余步骤已停止");
    expect(recoveryCanRecheck(verdict)).toBe(false);
    expect(executionRecoveryActions(verdict)).not.toContain("resume");
    expect(executionRecoveryNote(verdict)).not.toContain("续跑通过");
  });
  it("transient reads can be retried while confirmed conflicts cannot", () => {
    expect(recoveryCanRecheck({kind:"blocked",reason:"read_unavailable",detail:"unavailable"})).toBe(true);
    for(const reason of ["target_modified","material_missing","identity_mismatch"] as const)
      expect(recoveryCanRecheck({kind:"blocked",reason,detail:"opaque"})).toBe(false);
  });
  it("changing human text never changes a structured decision", () => {
    expect(recoveryBlockSummary({kind:"blocked",reason:"source_changed",detail:"unrelated language"})).toContain("来源已变化");
    expect(recoveryBlockSummary({kind:"blocked",detail:"来源已变化"})).toBeNull();
  });
});
