import {afterEach,expect,it,vi} from "vitest";
import {WholeInputIdentityUnavailable,WholeInputUnverifiable} from "@excel-bro/core/wholeSheetInput";
import {executeRecoverableQuery} from "./queryRecoveryHost";
import {bridgeErrorCode} from "./sdkBridgeHost";
import {readOfficeWholeSheetInput} from "./wholeSheetInput";
import {assertAssistantResponse} from "./contracts";
import {copyReadCall} from "./cellCopyLatest";

afterEach(()=>vi.unstubAllGlobals());

it("keeps a typed identity failure through the actual address query and shared bridge",async()=>{
 const call=await copyReadCall("Source","B2:B4",3);
 const error=new WholeInputIdentityUnavailable("PRIVATE_PATH PRIVATE_VALUE");
 let caught:unknown;
 try {await executeRecoverableQuery(call,["Source"],"Source",()=>{throw error;});}catch(e){caught=e;}
 expect(caught).toBe(error);expect(bridgeErrorCode(caught)).toBe("identity_unavailable");
});

it("keeps a transient read failure retryable rather than classifying every refusal as missing identity",async()=>{
 const call=await copyReadCall("Source","B2:B4",3);let caught:unknown;
 try {await executeRecoverableQuery(call,["Source"],"Source",()=>{throw new WholeInputUnverifiable();});}catch(e){caught=e;}
 expect(bridgeErrorCode(caught)).toBe("host_unavailable");
});

it("Office missing worksheet id fails before any cell values or setters are accessed",async()=>{
 let valueReads=0,setters=0;const range={load:vi.fn(),rowIndex:1,columnIndex:1,rowCount:3,columnCount:1,
  get values(){valueReads++;return [[1],[2],[3]];},set values(_v:unknown){setters++;}};
 const sheet={id:"",name:"Source",load:vi.fn(),getRange:()=>range};
 vi.stubGlobal("Office",{context:{document:{url:"https://example.test/identity.xlsx"}}});
 vi.stubGlobal("Excel",{run:async(callback:(c:unknown)=>unknown)=>callback({workbook:{worksheets:{getItem:()=>sheet}},sync:async()=>{}})});
 await expect(readOfficeWholeSheetInput("Source",["Source"],undefined,"B2:B4")).rejects.toBeInstanceOf(WholeInputIdentityUnavailable);
 expect(valueReads).toBe(0);expect(setters).toBe(0);
});

it("accepts the synchronized explicit failed outcome, without accepting unknown stop reasons",()=>{
 const response={kind:"answer",provider:"local",outcome:"failed",stopReason:"identity_unavailable",message:"缺少稳定身份"};
 expect(()=>assertAssistantResponse(response)).not.toThrow();
 expect(()=>assertAssistantResponse({...response,stopReason:"fabricated"})).toThrow();
});
