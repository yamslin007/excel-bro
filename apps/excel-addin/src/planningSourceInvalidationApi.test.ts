// @vitest-environment jsdom
import {afterEach,expect,it,vi} from "vitest";
import {notifyPlanningSourceInvalidated} from "./api";
import type {PlanningSourceInvalidationRequest} from "./contracts";
const request:PlanningSourceInvalidationRequest={turnId:"turn-original",hostId:"excel-office",expectedRevision:7,
  workbookIdentity:"url:file:///C:/Synthetic.xlsx",authorizedSheetNames:["Source"],checkpointKey:"a".repeat(64),
  checkpointSourceFingerprint:"first-source",sourceVerification:"verified",sourceFingerprint:"changed-source"};
const response={turnId:"turn-original",status:"failed",revision:8,invalidated:true,code:"SOURCE_CHANGED",message:"来源数据已变化，本次任务已停止。",retryable:false};
afterEach(()=>vi.unstubAllGlobals());
it("posts only the named checkpoint evidence through the negative-only route",async()=>{
  const fetch=vi.fn(async()=>new Response(JSON.stringify(response),{status:200}));vi.stubGlobal("fetch",fetch);
  expect(await notifyPlanningSourceInvalidated(request)).toEqual(response);
  expect(fetch).toHaveBeenCalledOnce();
  const [url,options]=fetch.mock.calls[0] as unknown as [string,RequestInit];
  expect(url.endsWith("/api/turn/source-invalidated")).toBe(true);
  expect(JSON.parse(String(options.body))).toEqual(request);
});
it.each([{turnId:"turn-other"},{revision:99},{status:"waiting_user"},{rows:[[459]]}])("does not accept mismatched or raw-content receipt %j",async(change)=>{
  vi.stubGlobal("fetch",vi.fn(async()=>new Response(JSON.stringify({...response,...change}),{status:200})));
  await expect(notifyPlanningSourceInvalidated(request)).rejects.toThrow();
});
