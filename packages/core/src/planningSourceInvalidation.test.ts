import { describe, expect, it } from "vitest";
import { assertPlanningSourceInvalidationResult } from "./planningSourceInvalidation";

const stopped={turnId:"turn-original",status:"failed",revision:8,invalidated:true,code:"SOURCE_CHANGED",message:"来源数据已变化，本次任务已停止。",retryable:false};
describe("source terminal receipt boundary",()=>{
  it("accepts the exact task terminal and an explicitly retryable unreadable result",()=>{
    expect(()=>assertPlanningSourceInvalidationResult(stopped,"turn-original")).not.toThrow();
    expect(()=>assertPlanningSourceInvalidationResult({...stopped,status:"waiting_user",invalidated:false,code:"PLANNING_CONTEXT_EVIDENCE_UNREADABLE",retryable:true},"turn-original")).not.toThrow();
  });
  it("refuses another task, a contradictory terminal and raw content on the metadata route",()=>{
    expect(()=>assertPlanningSourceInvalidationResult(stopped,"turn-other")).toThrow();
    expect(()=>assertPlanningSourceInvalidationResult({...stopped,status:"waiting_user"},"turn-original")).toThrow();
    expect(()=>assertPlanningSourceInvalidationResult({...stopped,rows:[[459]]},"turn-original")).toThrow();
  });
});
