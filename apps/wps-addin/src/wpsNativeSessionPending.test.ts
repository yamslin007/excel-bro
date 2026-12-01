/** 第二个窗格不该再为同一本簿 authorize 一次。
 *
 * 判据只读本地那份恢复指针：路径（按产品自己的规范化口径）+ 期限。这里按**规格**
 * 重算一次 hash（小写、正斜杠、sha256-hex），所以产品若换了口径，这几条会红。
 */
import {beforeEach,describe,expect,it} from "vitest";
import {pendingNativeRecovery,readNativeRecoveryLookup} from "./wpsNativeSession";
import capabilities from "../../../config/capabilities.json";

const KEY="excel-bro:wps-native-recovery-lookup";
const PATH="E:\\codex\\excel-bro\\outputs\\fixture\\Book.xlsx";

async function pathHash(path:string){
  const canonical=path.replace(/\\/g,"/").toLowerCase();
  const digest=await crypto.subtle.digest("SHA-256",new TextEncoder().encode(canonical));
  return Array.from(new Uint8Array(digest)).map(x=>x.toString(16).padStart(2,"0")).join("");
}

function application(path?:string){
  return {ActiveWorkbook: path===undefined ? undefined : {FullName: path}} as never;
}

async function saveLookup(path:string, executionId="11111111-1111-1111-1111-111111111111", ageMs=0){
  localStorage.setItem(KEY,JSON.stringify({executionId,workbookPathHash:await pathHash(path),
    writtenAt: Date.now()-ageMs}));
}

beforeEach(()=>localStorage.clear());

describe("pendingNativeRecovery",()=>{
  it("同一本簿有未过期的冻结任务时，返回它，第二个窗格据此不授权",async()=>{
    await saveLookup(PATH);
    const lookup=await pendingNativeRecovery(application(PATH));
    expect(lookup?.executionId).toBe("11111111-1111-1111-1111-111111111111");
    expect(lookup?.workbookPathHash).toBe(await pathHash(PATH));
  });

  it("路径写法不同（大小写/分隔符）仍认作同一本簿",async()=>{
    await saveLookup(PATH);
    expect(await pendingNativeRecovery(application("e:/codex/excel-bro/outputs/fixture/book.xlsx")))
      .not.toBeNull();
  });

  it("别的簿有冻结任务时，这本簿照常授权",async()=>{
    await saveLookup("E:\\other\\book.xlsx");
    expect(await pendingNativeRecovery(application(PATH))).toBeNull();
  });

  it("指针过期后不再挡授权",async()=>{
    const expired=(capabilities.wpsNativeSession.recoverySummarySeconds+1)*1000;
    await saveLookup(PATH,"22222222-2222-2222-2222-222222222222",expired);
    expect(await pendingNativeRecovery(application(PATH))).toBeNull();
  });

  it("没有簿、没有指针时都为 null：不猜、不阻塞",async()=>{
    expect(await pendingNativeRecovery(application(undefined))).toBeNull();
    expect(await pendingNativeRecovery(application(PATH))).toBeNull();
    expect(await readNativeRecoveryLookup(PATH)).toBeNull();
  });

  it("指针形状不合法（executionId 不是 uuid）时不算数",async()=>{
    localStorage.setItem(KEY,JSON.stringify({executionId:"not-a-uuid",
      workbookPathHash:await pathHash(PATH),writtenAt:Date.now()}));
    expect(await pendingNativeRecovery(application(PATH))).toBeNull();
  });
});
