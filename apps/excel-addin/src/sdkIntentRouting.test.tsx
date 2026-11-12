// @vitest-environment jsdom
/**
 * Excel 面板级接线：SDK 适配器下的意图路径。
 *
 * 这里驱动的是**真实面板**（`<App />` + 真实 composer 点击），不是纯函数：
 * 目标是证明"模型选了 SDK 时，本地不再预置计算结果，读表推迟到工具桥指针"。
 * 预置的 `dataResults` 会被服务端"不上传数据行"守卫拒绝，新工具桥就永远
 * 拿不到执行权 —— 这正是本轮要修的缺陷。
 */
import { cleanup, fireEvent, render, waitFor } from "@testing-library/react";
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import App from "./App";
import { ApiRequestError, checkIntent, understandMessage, streamAssistantResponse } from "./api";
import {
  captureWorkbookCatalog,
  captureWorkbookSourceFingerprint,
  captureSelectionContext,
  currentOfficeBridgeWorkbookIdentity,
  currentOfficeWorkbookIdentity
} from "./excel";
import { inspectOfficeAuthorizedTarget, officeAnalysisTargetEvidence } from "./officeAuthorizedTarget";
import { executeQueryTableTool } from "./dataTools";

const fixtures = vi.hoisted(() => ({
  snapshot: {
    name: "book.xlsx",
    workbookIdentity: "url:https://contoso.sharepoint.com/book.xlsx",
    sourceFingerprint: "fp-source-1",
    capturedAt: "2026-10-09T00:00:00Z",
    activeWorksheet: "Sheet1",
    worksheets: [
      {
        name: "Sheet1",
        sourceSheet: "Sheet1",
        usedRange: "A1:B3",
        rowCount: 3,
        columnCount: 2,
        headers: ["Category", "Level"],
        dataRows: [],
        truncated: false
      }
    ]
  },
  target: {
    fileKey: "office:book-1",
    name: "book.xlsx",
    sheets: [{ id: "sheet-1", name: "Sheet1" }],
    selected: ["sheet-1"]
  }
}));

vi.mock("./api", async (importOriginal) => ({
  ...(await importOriginal<typeof import("./api")>()),
  listWorksheetCheckpoints: vi.fn(async () => []),
  checkHealth: vi.fn(async () => ({ status: "ok", modelConfigured: true })),
  /* 发现未完成执行：默认"这个工作簿没有待续写的执行"。
     未替身时产品会真发 GET，测试的网络闸门会直接让用例失败 —— 也就是说，
     每条挂载 App 的用例都必须显式表态"这个簿有没有未完成执行"。 */
  listPendingOfficeExecutions: vi.fn(async (workbookIdentity: string) => ({
    schemaVersion: 1 as const,
    namespace: "office" as const,
    workbookIdentity,
    limit: 20,
    truncated: false,
    candidates: []
  })),
  listModels: vi.fn(async () => ({
    defaultModelId: "claude-agent-sdk",
    models: [
      {
        id: "claude-agent-sdk",
        label: "Claude Agent SDK",
        modelId: "claude-agent-sdk",
        baseUrl: "http://localhost",
        supportsVision: false,
        available: true
      }
    ]
  })),
  getModelSettings: vi.fn(async () => ({ connectionCount: 1 })),
  understandMessage: vi.fn(),
  checkIntent: vi.fn(),
  streamAssistantResponse: vi.fn(),
  getPlanningTaskStatus: vi.fn(),
  continuePlanningTask: vi.fn()
}));

vi.mock("./excel", async (importOriginal) => ({
  ...(await importOriginal<typeof import("./excel")>()),
  isRunningInExcel: () => true,
  captureWorkbookCatalog: vi.fn(async () => ({
    ...fixtures.snapshot,
    catalogOnly: true,
    worksheets: fixtures.snapshot.worksheets.map((sheet) => ({
      ...sheet,
      headers: [],
      dataRows: []
    }))
  })),
  captureWorkbookStructure: vi.fn(async () => fixtures.snapshot),
  captureWorkbook: vi.fn(async () => fixtures.snapshot),
  captureWorkbookSourceFingerprint: vi.fn(async () => "fp-source-1"),
  captureSelectionContext: vi.fn(async () => ({
    activeWorksheet: "Sheet1",
    selectedRange: "A1:B3"
  })),
  watchWorkbookStructureChanges: vi.fn(async () => () => {}),
  currentOfficeWorkbookIdentity: vi.fn(
    () => "url:https://contoso.sharepoint.com/book.xlsx"
  ),
  /*
   * 桥/规划读的是 `currentOfficeBridgeWorkbookIdentity`（已保存 = url:，未保存 = 会话内
   * 对象身份）。用例里不需要造会话身份，**委托**给上面那个 mock：这样"换簿""读不到"
   * 这两类注入对它同样生效，判据仍然是面板真的重读了一次。
   */
  currentOfficeBridgeWorkbookIdentity: vi.fn()
}));

vi.mock("./officeAuthorizedTarget", async (importOriginal) => ({
  ...(await importOriginal<typeof import("./officeAuthorizedTarget")>()),
  inspectOfficeAuthorizedTarget: vi.fn(async () => fixtures.target),
  inspectOfficeScopeAdmission: vi.fn(async (names: readonly string[]) => ({
    items: names.map((id) => ({ id, status: "ready", reason: "none" })),
    target: await inspectOfficeAuthorizedTarget(names)
  })),
  confirmOfficeAuthorizedScope: vi.fn(async (_names, confirm, expected) => confirm(expected)),
  officeAnalysisTargetEvidence: vi.fn(async () => ({ key: "target-1", conclusive: true }))
}));

vi.mock("./dataTools", async (importOriginal) => ({
  ...(await importOriginal<typeof import("./dataTools")>()),
  executeQueryTableTool: vi.fn()
}));

beforeEach(() => {
  localStorage.clear();
  vi.clearAllMocks();
  fixtures.target.sheets[0].name = "Sheet1";
  fixtures.snapshot.worksheets[0].name = "Sheet1";
  fixtures.snapshot.worksheets[0].sourceSheet = "Sheet1";
  fixtures.snapshot.activeWorksheet = "Sheet1";
  vi.mocked(officeAnalysisTargetEvidence).mockResolvedValue({ key: "target-1", conclusive: true });
  vi.spyOn(console, "log").mockImplementation(() => {});
  vi.mocked(inspectOfficeAuthorizedTarget).mockResolvedValue(fixtures.target);
  vi.mocked(currentOfficeWorkbookIdentity).mockReturnValue(
    "url:https://contoso.sharepoint.com/book.xlsx"
  );
  // 桥身份委托给同一个 mock：换簿/读不到两类注入对它同样生效。
  vi.mocked(currentOfficeBridgeWorkbookIdentity).mockImplementation(() =>
    currentOfficeWorkbookIdentity()
  );
  vi.mocked(captureSelectionContext).mockResolvedValue({
    activeWorksheet: "Sheet1",
    selectedRange: "A1:B3"
  });
  releaseStream = () => {};
  vi.stubGlobal("Office", {
    context: { document: { url: "https://contoso.sharepoint.com/book.xlsx" } },
    onReady: (cb: () => void) => cb()
  });
  Element.prototype.scrollIntoView = vi.fn();
});
afterEach(() => {
  releaseStream();
  cleanup();
  vi.unstubAllGlobals();
  vi.restoreAllMocks();
});

async function send(text: string) {
  const view = render(<App />);
  await waitFor(() => expect(vi.mocked(captureWorkbookCatalog)).toHaveBeenCalled());
  await waitFor(() =>
    expect(
      view.container.querySelector<HTMLButtonElement>(".model-picker-trigger")?.title
    ).toContain("当前模型")
  );
  fireEvent.change(view.container.querySelector(".composer textarea")!, {
    target: { value: text }
  });
  fireEvent.click(view.getByRole("button", { name: /^发送$/ }));
  return view;
}

const toolRequestIntent = {
  kind: "tool_request" as const,
  provider: "model" as const,
  summary: "统计记录",
  confirmedPrompt: "有多少条记录",
  request: {
    id: "q1",
    tool: "query_table" as const,
    arguments: {
      mode: "aggregate" as const,
      metrics: [{ operation: "countRows" as const, outputName: "记录数" }]
    }
  }
};

describe("Excel 面板：SDK 适配器的意图路径", () => {
  it.each(["task", "scope", "file"] as const)("已收起提醒后，新的 %s 阻断自动展开且不运行查询", async (change) => {
    vi.mocked(officeAnalysisTargetEvidence).mockResolvedValue({key:"target-1",conclusive:false});
    vi.mocked(understandMessage).mockResolvedValue({kind:"needs_workbook_context",summary:"只读查询",provider:"model"});
    const view=await send("只读取 Sheet1!B2:B4，不修改内容。");
    await waitFor(()=>expect(view.queryByRole("button",{name:"确认范围并继续"})).not.toBeNull());
    const pending=view.container.querySelector<HTMLDetailsElement>(".composer-pending")!;
    fireEvent.click(pending.querySelector("summary")!);
    expect(pending.open).toBe(false);
    if(change==="file") vi.mocked(inspectOfficeAuthorizedTarget).mockResolvedValue({...fixtures.target,fileKey:"office:other",name:"新文件.xlsx"});
    if(change==="scope") vi.mocked(inspectOfficeAuthorizedTarget).mockResolvedValue({...fixtures.target,
      sheets:[...fixtures.target.sheets,{id:"other",name:"另一张表"}],selected:["other"]});
    const draft=view.container.querySelector<HTMLTextAreaElement>(".composer textarea")!;
    fireEvent.change(draft,{target:{value:"只读取 Sheet1!B2:B4 的现有值，不修改内容。"}});
    await waitFor(()=>expect((view.getByRole("button",{name:/^发送$/}) as HTMLButtonElement).disabled).toBe(false));
    fireEvent.click(view.getByRole("button",{name:/^发送$/}));
    await waitFor(()=>expect(pending.open).toBe(true));
    expect(pending.querySelector("summary")?.textContent).toContain(change==="file"?"文件已变化":change==="scope"?"另一张表":"读取范围待确认");
    expect(vi.mocked(streamAssistantResponse)).not.toHaveBeenCalled();
    expect(executeQueryTableTool).not.toHaveBeenCalled();
  });
  it.each(["read_only", "write_preview"] as const)("tool_request 保留目标 %s，不预置 dataResults", async (planningGoal) => {
    vi.mocked(understandMessage).mockResolvedValue({
      kind: "needs_workbook_context",
      summary: "统计记录",
      provider: "model"
    });
    vi.mocked(checkIntent).mockResolvedValue({ ...toolRequestIntent, planningGoal });
    vi.mocked(streamAssistantResponse).mockResolvedValue({
      kind: "answer",
      provider: "model",
      message: "已按工具桥结果作答"
    });

    await send("有多少条记录");

    await waitFor(() => expect(streamAssistantResponse).toHaveBeenCalledOnce());
    const request = vi.mocked(streamAssistantResponse).mock.calls[0][0] as {
      dataResults?: unknown[];
      planningReadPolicy?: string;
      planningGoal?: string;
    };
    expect(request.dataResults).toEqual([]);
    expect(request.planningReadPolicy).toBe("none");
    expect(request.planningGoal).toBe(planningGoal);
    // 本地预置计算与全表读取都不该发生：读表要等到桥指针回来那一刻。
    expect(executeQueryTableTool).not.toHaveBeenCalled();
  });
});

/**
 * 缺陷 2：桥的 live context 曾经返回**规划启动时**的闭包快照。
 *
 * 那样一来，"等待期间宿主/来源变了"根本测不出来 —— 复核拿的是同一个静止现场。
 * 这里用面板真实链路证明：绑定之后改了宿主身份或源指纹，桥**一个宿主单元格
 * 都不读**，只回固定错误码。
 */
const OP = "op_" + "7".repeat(32);
const FP = "a".repeat(64);
const RESULT_REF = "res_" + "5".repeat(32);

let releaseStream: () => void = () => {};

function stubBridgeFetch(
  options: {
    pollCall?: Record<string,unknown>;
    resultFromReceipt?: boolean;
    /** `/api/sdk/tool-bridge/result` 的响应体；不给则给一份最小可用的真值。 */
    result?: unknown;
    /** result 端点的 HTTP 状态（>400 用来模拟"已过保留期/授权不符"）。 */
    resultStatus?: number;
    /** 轮询一旦发出就回调 —— 表示"已经进入等待期"，此刻改宿主现场最贴切。 */
    onPoll?: () => void;
  } = {}
) {
  const captured: Array<{ url: string; body: Record<string, unknown> }> = [];
  vi.stubGlobal(
    "fetch",
    vi.fn(async (url: string, init?: RequestInit) => {
      const target = String(url);
      captured.push({
        url: target,
        body: JSON.parse(String(init?.body ?? "{}"))
      });
      if (target.includes("/receipt")) {
        return jsonResponse({ status: "accepted", code: null }, 200);
      }
      if (target.includes("/result")) {
        const status = options.resultStatus ?? 200;
        if (status >= 400) return jsonResponse({ detail: { code: "RESULT_EXPIRED" } }, status);
        return jsonResponse(
          (options.resultFromReceipt ? {...(captured.find(c=>c.url.includes("/receipt"))?.body.receipt as {result:object})?.result,resultRef:RESULT_REF} : options.result) ?? {
            resultRef: RESULT_REF,
            title: "记录数",
            headers: ["记录数"],
            rows: [[3]],
            sourceSheets: ["Sheet1"],
            warnings: [],
            complete: true,
            calculation: "计数",
            scannedRows: 3
          },
          200
        );
      }
      options.onPoll?.();
      return jsonResponse(
        {
          calls: [
            options.pollCall ?? {
              operationId: OP,
              tool: "query_table",
              arguments: {
                mode: "aggregate",
                scope: "selected",
                metrics: [{ operation: "countRows", outputName: "记录数" }]
              },
              requestFingerprint: FP,
              expiresAt: 0
            }
          ],
          generation: 1
        },
        200
      );
    })
  );
  return captured;
}

function jsonResponse(payload: unknown, status: number): Response {
  return new Response(JSON.stringify(payload), {
    status,
    headers: { "Content-Type": "application/json" }
  });
}

/** 本地查询成功的最小结果（真实链路里由确定性计算产出）。 */
const queryToolResult = {
  id: "q1",
  tool: "query_table" as const,
  title: "记录数",
  headers: ["记录数"],
  rows: [[3]],
  sourceSheets: ["Sheet1"],
  scannedRows: 3,
  complete: true,
  calculation: "计数",
  warnings: []
};

/**
 * 走到"桥指针已到达、回执已发出"为止；`streamAssistantResponse` 会挂住，
 * 让本轮规划停在进行中 —— 只有这样才能在**等待期间**改变宿主现场。
 * 用完调用 `releaseStream()` 收尾。
 */
async function startBridgeTurn(
  captured: Array<{ url: string; body: Record<string, unknown> }>
) {
  vi.mocked(understandMessage).mockResolvedValue({
    kind: "needs_workbook_context",
    summary: "统计记录",
    provider: "model"
  });
  vi.mocked(checkIntent).mockResolvedValue(toolRequestIntent);
  vi.mocked(streamAssistantResponse).mockImplementation(async (_request, hooks) => {
    hooks?.onProgress?.({
      status: "started",
      stepId: "bridge.query_table",
      bridgeTool: { operationId: OP, tool: "query_table" }
    } as never);
    await new Promise<void>((resolve) => {
      releaseStream = resolve;
    });
    return { kind: "answer", provider: "model", message: "完成" };
  });
  const view = await send("有多少条记录");
  await waitFor(() =>
    expect(captured.some((c) => c.url.includes("/receipt"))).toBe(true)
  );
  return view;
}

describe("Excel 面板：桥执行前重读宿主现场（不是启动快照）", () => {
  it("等待期间宿主身份被换 → 拒读，只回 source_changed", async () => {
    let identity = "url:https://contoso.sharepoint.com/book.xlsx";
    vi.mocked(currentOfficeWorkbookIdentity).mockImplementation(() => identity);
    vi.mocked(executeQueryTableTool).mockResolvedValue(queryToolResult as never);
    /*
     * 轮询一发出就说明绑定已经建好、正等宿主执行；此刻换掉宿主身份。
     * "绑定时的身份"和"执行前复核读到的身份"是两次真读，差一次就必须拒 ——
     * 旧实现拿的是规划启动时的闭包快照，它会当成"没变化"继续读表。
     */
    const captured = stubBridgeFetch({
      onPoll: () => {
        identity = "url:https://contoso.sharepoint.com/other.xlsx";
      }
    });

    await startBridgeTurn(captured);
    releaseStream();

    const receipt = captured.find((c) => c.url.includes("/receipt"))?.body
      .receipt as Record<string, unknown>;
    expect(receipt).toEqual({ errorCode: "source_changed" });
    expect(executeQueryTableTool).not.toHaveBeenCalled();
  });

  /*
   * 身份与**源值**是两条独立判据。只测身份会漏掉"同一个文件、同一张表，
   * 但用户把数字改掉了" —— 那正是最危险的一种：身份没变，答案已经错了。
   */
  it("等待期间源值变化（身份不变）→ 同样拒读，只回 source_changed", async () => {
    let fingerprint = "fp-source-1";
    const captured = stubBridgeFetch({
      // 轮询一发出就说明进了等待期；此刻源值被改动。
      onPoll: () => {
        fingerprint = "fp-source-2";
      }
    });
    vi.mocked(captureWorkbookSourceFingerprint).mockImplementation(async () =>
      fingerprint
    );
    vi.mocked(executeQueryTableTool).mockResolvedValue(queryToolResult as never);

    await startBridgeTurn(captured);
    releaseStream();

    const receipt = captured.find((c) => c.url.includes("/receipt"))?.body
      .receipt as Record<string, unknown>;
    expect(receipt).toEqual({ errorCode: "source_changed" });
    // 负向断言要有正向锚点：指纹确实被真读了三次 —— 本轮来源基线一次、
    // 绑定一次、执行前复核一次（前两次必须同值，第三次变了才拒）。
    expect(captureWorkbookSourceFingerprint).toHaveBeenCalledTimes(3);
    expect(executeQueryTableTool).not.toHaveBeenCalled();
  });

  it("运行途中宿主身份读不到时 fail-closed：不读表，回 unauthorized_scope", async () => {
    const captured = stubBridgeFetch({ onPoll: () => {
      vi.mocked(currentOfficeWorkbookIdentity).mockImplementation(() => {
        throw new Error("Office 上下文不可用：D:\\敏感\\x.xlsx");
      });
    } });
    vi.mocked(executeQueryTableTool).mockResolvedValue(queryToolResult as never);
    await startBridgeTurn(captured);
    releaseStream();

    const receipt = captured.find((c) => c.url.includes("/receipt"))?.body;
    expect((receipt?.receipt as Record<string, unknown>)?.errorCode).toBeTruthy();
    expect(executeQueryTableTool).not.toHaveBeenCalled();
    expect(JSON.stringify(receipt)).not.toContain("敏感");
  });

  it("建立桥时宿主读不到：不发送规划，不等待工具指针", async () => {
    const captured = stubBridgeFetch();
    vi.mocked(understandMessage).mockResolvedValue({
      kind: "needs_workbook_context", summary: "统计记录", provider: "model"
    });
    vi.mocked(checkIntent).mockResolvedValue(toolRequestIntent);
    vi.mocked(currentOfficeWorkbookIdentity).mockImplementation(() => {
      throw new Error("Office 上下文不可用：D:\\敏感\\x.xlsx");
    });
    const view = await send("有多少条记录");
    await waitFor(() => expect(view.container.textContent).toContain("没有发送规划请求"));
    expect(streamAssistantResponse).not.toHaveBeenCalled();
    expect(captured).toHaveLength(0);
    expect(executeQueryTableTool).not.toHaveBeenCalled();
    expect(view.container.textContent).not.toContain("敏感");
  });
});

/**
 * 任务结束、桥已停止轮询之后，结果卡仍要能按引用把值取回来。
 *
 * 这条通路在会话关闭后走的是**授权归属**校验（服务端不再看活跃会话），
 * 所以请求体里必须回带**产生该结果那一轮**的绑定。结果过了保留期或授权不符时，
 * 界面要如实说"不可用"，绝不渲染一张空表冒充成功。
 */
describe("Excel 面板：完成后按引用取回结果 / 结果不可用", () => {
  it("read_only 正常面板：读取范围首次展开，收起不弹回，确认只继续原查询一次",async()=>{
    fixtures.target.sheets[0].name="综合票房";
    fixtures.snapshot.worksheets[0].name="综合票房";
    fixtures.snapshot.worksheets[0].sourceSheet="综合票房";
    fixtures.snapshot.activeWorksheet="综合票房";
    vi.mocked(captureSelectionContext).mockResolvedValue({activeWorksheet:"综合票房",selectedRange:"B2:B4"});
    vi.mocked(officeAnalysisTargetEvidence).mockResolvedValue({key:"target-1",conclusive:false});
    const {createOfficeTestHost,installOfficeTestHost}=await import("./officeTestHost");
    const host=createOfficeTestHost({url:"https://contoso.sharepoint.com/book.xlsx",sheets:[{name:"综合票房",values:[["label","value"],["a",17.125],["b",-28.75],["c",309.5]]}],activeSheet:"综合票房"});
    installOfficeTestHost(host);const writes:unknown[]=[];host.transformWrites(()=>true,(v,e)=>{writes.push(e);return v;});
    const captured=stubBridgeFetch({resultFromReceipt:true,pollCall:{operationId:OP,tool:"query_table",planningGoal:"read_only",requestFingerprint:FP,expiresAt:0,
      arguments:{mode:"rows",scope:"selected",sheets:["综合票房"],range:"B2:B4",hasHeaders:false,readSemantics:"cells",limit:3}}});
    vi.mocked(understandMessage).mockResolvedValue({kind:"needs_workbook_context",summary:"读取三格",provider:"model"});
    vi.mocked(checkIntent).mockResolvedValue({...toolRequestIntent,planningGoal:"read_only"});
    vi.mocked(streamAssistantResponse).mockImplementation(async(request,hooks)=>{
      expect(request.planningGoal).toBe("read_only");
      hooks?.onProgress?.({status:"started",stepId:"bridge.query_table",bridgeTool:{operationId:OP,tool:"query_table"}} as never);
      await waitFor(()=>expect(captured.some(c=>c.url.includes("/receipt"))).toBe(true));
      return {kind:"answer",provider:"model",message:"按地址读取完成",localResult:{resultRef:RESULT_REF,title:"原值",headers:["列1"],rowCount:3,columnCount:1,sourceSheets:["综合票房"],complete:true}};
    });
    const prompt="只读取「综合票房」B2:B4 的三个现有数值，按 B2、B3、B4 的地址顺序列出。B2也是数据，不是表头。不修改任何单元格、公式或格式。";
    const view=await send(prompt);
    await waitFor(()=>expect(view.queryByRole("button",{name:"确认范围并继续"})).not.toBeNull());
    const pending=view.container.querySelector<HTMLDetailsElement>(".composer-pending")!;
    expect(pending.open).toBe(true);
    expect(pending.querySelector(".target-scope-notice")?.textContent).toContain("将读取：book.xlsx · 综合票房");
    expect(pending.querySelector("summary")?.textContent).toContain("读取范围待确认");
    const draft=view.container.querySelector<HTMLTextAreaElement>(".composer textarea")!;
    draft.focus();
    fireEvent.click(pending.querySelector("summary")!);
    for(let i=0;i<3;i++) fireEvent.change(draft,{target:{value:prompt+" ".repeat(i+1)}});
    expect(pending.open).toBe(false);
    expect(document.activeElement).toBe(draft);
    expect(draft.value.trim()).toBe(prompt);
    expect(vi.mocked(streamAssistantResponse)).not.toHaveBeenCalled();
    expect(writes).toEqual([]);
    fireEvent.click(pending.querySelector("summary")!);
    const confirm=view.getByRole("button",{name:"确认范围并继续"});
    fireEvent.click(confirm);fireEvent.click(confirm);
    await waitFor(()=>expect(view.container.querySelector(".local-result-card-table")).not.toBeNull());
    const receipt=captured.find(c=>c.url.includes("/receipt"))!.body.receipt as {result:unknown};
    expect(receipt).toMatchObject({result:{rows:[[17.125],[-28.75],[309.5]]}});
    expect(receipt.result).not.toHaveProperty("queryRecoveryEvidence");
    expect(view.container.querySelector(".local-result-card-table")!.textContent).toContain("17.125");
    expect(writes).toEqual([]);
    expect(vi.mocked(streamAssistantResponse)).toHaveBeenCalledTimes(1);
    expect(view.container.querySelector(".target-scope-notice")).toBeNull();
    expect(captured.some(c=>c.url.includes("office-execution"))).toBe(false);
  });
  const localResultPointer = {
    resultRef: RESULT_REF,
    title: "记录数",
    headers: ["记录数"],
    rowCount: 1,
    columnCount: 1,
    sourceSheets: ["Sheet1"],
    complete: true
  };

  async function finishTurnWithLocalResult(
    captured: Array<{ url: string; body: Record<string, unknown> }>, progressOnly = false
  ) {
    vi.mocked(understandMessage).mockResolvedValue({
      kind: "needs_workbook_context",
      summary: "统计记录",
      provider: "model"
    });
    vi.mocked(checkIntent).mockResolvedValue(toolRequestIntent);
    vi.mocked(streamAssistantResponse).mockImplementation(async (request, hooks) => {
      if (progressOnly) hooks?.onProgress?.({ schemaVersion: 1, operationId: request.turnId!,
        sequence: 1, phase: "planning", stepId: "python.completed", status: "completed",
        title: "隔离分析完成", timestamp: new Date().toISOString(), pythonResult: localResultPointer });
      return {
      kind: "answer",
      provider: "model",
      message: "共 3 条记录",
      localResult: progressOnly ? undefined : localResultPointer
    };
    });
    const view = await send("有多少条记录");
    await waitFor(() =>
      expect(captured.some((c) => c.url.includes("/result"))).toBe(true)
    );
    return view;
  }

  it.each([false, true])("桥已停：按引用取回该轮绑定并渲染真实值（仅进度事件=%s）", async (progressOnly) => {
    const captured = stubBridgeFetch();
    const view = await finishTurnWithLocalResult(captured, progressOnly);

    await waitFor(() =>
      expect(view.container.querySelector(".local-result-card-table")).not.toBeNull()
    );
    const table = view.container.querySelector(".local-result-card-table");
    expect(table?.textContent).toContain("记录数");
    expect(table?.textContent).toContain("3");
    expect(
      view.container.querySelector(".local-result-card-calculation")?.textContent
    ).toContain("计数");

    const body = captured.find((c) => c.url.includes("/result"))?.body;
    expect(body).toMatchObject({
      hostId: "excel-office",
      workbookName: "book.xlsx",
      workbookIdentity: "url:https://contoso.sharepoint.com/book.xlsx",
      sourceFingerprint: "fp-source-1",
      resultRef: RESULT_REF
    });
    // 任务身份必须是**这一轮**的 turnId，不是随便一个占位。
    expect(String(body?.taskId)).toMatch(/^turn-/);
  });

  it("结果已过保留期 / 授权不符：如实说不可用，不渲染空表冒充成功", async () => {
    const captured = stubBridgeFetch({ resultStatus: 410 });
    const view = await finishTurnWithLocalResult(captured);

    await waitFor(() =>
      expect(
        view.container.querySelector(".local-result-card-unavailable")
      ).not.toBeNull()
    );
    // 负向断言配正向锚点：卡片本身在（说明确实走到了这一步），只有表没渲染。
    expect(view.container.querySelector(".local-result-card")).not.toBeNull();
    expect(view.container.querySelector(".local-result-card-table")).toBeNull();
    expect(
      view.container.querySelector(".local-result-card-unavailable")?.textContent
    ).toContain("保留期");
  });

  it("结果先可读后过期404：连续重开不复用缓存或自动重算", async () => {
    const options={resultStatus:200};
    const captured=stubBridgeFetch(options);
    const first=await finishTurnWithLocalResult(captured);
    await waitFor(()=>expect(first.container.querySelector(".local-result-card-table")).not.toBeNull());
    const calls=vi.mocked(streamAssistantResponse).mock.calls.length;
    first.unmount(); options.resultStatus=404;
    for(let index=0;index<2;index++) {
      const reopened=render(<App/>);
      await waitFor(()=>expect(reopened.container.querySelector(".local-result-card-unavailable")).not.toBeNull());
      expect(reopened.container.querySelector(".local-result-card-table")).toBeNull();
      expect(reopened.container.textContent).toContain("请重新发起查询");
      expect(vi.mocked(streamAssistantResponse)).toHaveBeenCalledTimes(calls);
      reopened.unmount();
    }
    expect(captured.filter(c=>c.url.includes("/result"))).toHaveLength(3);
    expect(captured.some(c=>c.url.includes("/executions"))).toBe(false);
  });

  it("面板重开（新的加载项会话）：结果卡靠**该轮**绑定按引用再取回，不依赖活跃会话", async () => {
    const captured = stubBridgeFetch();
    const first = await finishTurnWithLocalResult(captured);
    await waitFor(() =>
      expect(first.container.querySelector(".local-result-card-table")).not.toBeNull()
    );
    const firstCalls = captured.filter((item) => item.url.includes("/result"));
    expect(firstCalls.length).toBe(1);

    // 重开：当前加载项会话里已没有任何桥状态，只剩对话历史（localStorage）。
    first.unmount();
    const second = render(<App />);
    await waitFor(() =>
      expect(second.container.querySelector(".local-result-card-table")).not.toBeNull()
    );
    expect(
      second.container.querySelector(".local-result-card-table")?.textContent
    ).toContain("3");
    // 正向证明"是**重新**取回来的"：/result 又发了一次，且带着同一轮的绑定。
    const resultCalls = captured.filter((item) => item.url.includes("/result"));
    expect(resultCalls.length).toBe(2);
    expect(resultCalls[1].body).toMatchObject({
      taskId: firstCalls[0].body.taskId,
      hostId: "excel-office",
      workbookIdentity: "url:https://contoso.sharepoint.com/book.xlsx",
      resultRef: RESULT_REF
    });
  });
});

/*
 * A1-E3：**来源在规划期间变化**是本次任务的终态，不是一次普通失败。
 *
 * 服务端就此结束本轮（409 / SOURCE_CHANGED / 不可重试），面板必须：
 *   ① 把"来源已变化、任务已停止、请按最新数据重新发起"如实说出来；
 *   ② 不把它演成"已完成"，也不演成"用户暂停"（暂停会带一个继续入口 ——
 *      而这条任务已经没有可继续的现场了）；
 *   ③ 一个单元格都不写；
 *   ④ 用户明确重新发起后，新一轮仍能正常走（不是把面板卡死）。
 */
describe("Excel 面板：来源变化后的停止（A1-E3）", () => {
  const STOP_MESSAGE =
    "来源已变化，当前任务已停止：没有继续读取来源、没有继续计算，也没有写入。请按最新数据重新发起需求。";

  it("显示停止原因、不产生继续入口、不写入；重新发起仍可正常完成", async () => {
    vi.mocked(understandMessage).mockResolvedValue({
      kind: "needs_workbook_context",
      summary: "统计记录",
      provider: "model"
    });
    vi.mocked(checkIntent).mockResolvedValue(toolRequestIntent);
    vi.mocked(streamAssistantResponse).mockRejectedValueOnce(
      new ApiRequestError(409, "SOURCE_CHANGED", STOP_MESSAGE, false)
    );

    const view = await send("有多少条记录");

    await waitFor(() =>
      expect(view.container.textContent).toContain("来源已变化")
    );
    // ① 原文照转（服务端是唯一一份文案，前端不另写一句）。
    expect(view.container.textContent).toContain(STOP_MESSAGE);
    // ② 不是"已完成"，也不是"暂停"：活动卡以失败收尾，且没有继续入口。
    expect(
      view.container.querySelector(".task-progress-timeline")?.getAttribute("data-status")
    ).toBe("failed");
    expect(view.queryByRole("button", { name: /继续/ })).toBeNull();
    // ③ 没有计划就没有写入路径：连预览卡都不该出现。
    expect(view.container.querySelector(".inline-plan")).toBeNull();
    expect(view.container.querySelector(".local-result-card-table")).toBeNull();
    // 桥已经停：本轮不再发起任何一次宿主读表。
    expect(vi.mocked(executeQueryTableTool)).not.toHaveBeenCalled();

    // ④ 用户明确重新发起：新一轮按当前数据重新规划，正常完成。
    vi.mocked(streamAssistantResponse).mockResolvedValueOnce({
      kind: "answer",
      provider: "model",
      message: "已按最新数据重新计算",
      turnId: "turn-restarted"
    } as never);
    fireEvent.change(view.container.querySelector(".composer textarea")!, {
      target: { value: "按最新数据重新统计一次" }
    });
    fireEvent.click(view.getByRole("button", { name: /^发送$/ }));
    await waitFor(() =>
      expect(view.container.textContent).toContain("已按最新数据重新计算")
    );
    expect(vi.mocked(streamAssistantResponse)).toHaveBeenCalledTimes(2);
  });
});

describe('明确来源缺授权：原查询进入真实选表器', () => {
  it('等待期间零来源读取；草稿不授权；正式确认两次只接续一次，仍按原区域读取', async () => {
    const originalSheets=[...fixtures.snapshot.worksheets], originalTarget={...fixtures.target,sheets:[...fixtures.target.sheets]};
    const reads:Array<[string,string]>=[];
    const {createOfficeTestHost,installOfficeTestHost}=await import('./officeTestHost');
    const host=createOfficeTestHost({url:'https://contoso.sharepoint.com/book.xlsx',activeSheet:'汇总表',
      sheets:[{name:'综合票房',values:[['影片','票房'],['影片1',17.125],['影片2',-28.75],['影片3',309.5]]},
              {name:'汇总表',values:[['影片','票房'],['影片1',-101],['影片2',-202],['影片3',-303]]}],
      onReadValues:(name,address)=>reads.push([name,address])});
    installOfficeTestHost(host);
    const documentRef=Office.context.document;
    const captured=stubBridgeFetch({resultFromReceipt:true,pollCall:{operationId:OP,tool:'query_table',planningGoal:'read_only',requestFingerprint:FP,expiresAt:0,
      arguments:{mode:'rows',sheets:['综合票房'],range:'B2:B4',hasHeaders:false,readSemantics:'cells',limit:3}}});
    const names=['综合票房','汇总表'];
    fixtures.snapshot.worksheets=names.map(name=>({...originalSheets[0],name,sourceSheet:name}));
    fixtures.snapshot.activeWorksheet='汇总表';
    Object.assign(fixtures.target,{fileRef:documentRef,sheets:names.map((name,i)=>({id:`id-${i}`,name})),selected:['id-1']});
    vi.mocked(inspectOfficeAuthorizedTarget).mockImplementation(async(selected)=>({...fixtures.target,
      selected:selected===null?['id-1']:selected.map(name=>fixtures.target.sheets.find(sheet=>sheet.name===name)?.id??'missing')}));
    vi.mocked(captureSelectionContext).mockResolvedValue({activeWorksheet:'汇总表',selectedRange:'A1'});
    vi.mocked(understandMessage).mockResolvedValue({kind:'needs_workbook_context',summary:'读取来源',provider:'model'});
    vi.mocked(checkIntent).mockResolvedValue({...toolRequestIntent,turnId:'turn-source-auth',planningGoal:'read_only',
      request:{id:'three-cells',tool:'query_table',arguments:{mode:'rows',sheets:['综合票房'],range:'B2:B4',hasHeaders:false,readSemantics:'cells',limit:3}}});
    vi.mocked(streamAssistantResponse).mockImplementation(async(_request,hooks)=>{
      hooks?.onProgress?.({status:'started',stepId:'bridge.query_table',bridgeTool:{operationId:OP,tool:'query_table'}} as never);
      await waitFor(()=>expect(captured.some(item=>item.url.includes('/receipt'))).toBe(true));
      return {kind:'answer',provider:'model',message:'原查询完成',localResult:{resultRef:RESULT_REF,title:'原值',headers:['列1'],rowCount:3,columnCount:1,sourceSheets:['综合票房'],complete:true}};
    });
    try {
      const view=await send('只读取「综合票房」B2:B4 的三个现有数值。B2也是数据，不修改任何单元格。');
      await waitFor(()=>expect(view.getByRole('region',{name:'原查询等待选表'})).toBeTruthy());
      const region=view.getByRole('region',{name:'原查询等待选表'});
      expect(region.closest('.composer-input-region')).not.toBeNull();
      expect(view.queryByRole('button',{name:'提交回答'})).toBeNull();
      expect(view.queryByRole('button',{name:'发送'})).toBeNull();
      expect(streamAssistantResponse).not.toHaveBeenCalled();expect(executeQueryTableTool).not.toHaveBeenCalled();expect(reads).toEqual([]);
      fireEvent.click(view.getByRole('button',{name:/^选择工作表$/}));
      await waitFor(()=>expect(view.getByRole('button',{name:'确认并继续查询'})).toBeTruthy());
      const sourceButton=Array.from(view.container.querySelectorAll<HTMLButtonElement>('.workbook-sheet-list button')).find(button=>button.textContent?.includes('综合票房'))!;
      fireEvent.click(sourceButton);
      await waitFor(()=>expect(sourceButton.getAttribute('class')).toContain('selected'));
      expect(streamAssistantResponse).not.toHaveBeenCalled();
      const confirm=view.getByRole('button',{name:'确认并继续查询'});
      fireEvent.click(confirm);fireEvent.click(confirm);
      await waitFor(()=>expect(streamAssistantResponse).toHaveBeenCalledTimes(1));
      await waitFor(()=>expect(view.container.querySelector('.local-result-card-table')).not.toBeNull());
      expect(captured.find(item=>item.url.includes('/receipt'))!.body.receipt).toMatchObject({result:{rows:[[17.125],[-28.75],[309.5]]}});
      expect(reads.length).toBeGreaterThan(0);expect(reads.every(([name,address])=>name==='综合票房'&&address==='B2:B4')).toBe(true);
      expect(host.originalWrites()).toEqual([]);
      expect(checkIntent).toHaveBeenCalledTimes(1);
      expect(vi.mocked(streamAssistantResponse).mock.calls[0][0]).toMatchObject({turnId:'turn-source-auth',planningGoal:'read_only'});
      expect(view.container.querySelectorAll('.conversation-message.user')).toHaveLength(1);
    } finally {
      fixtures.snapshot.worksheets=originalSheets;fixtures.snapshot.activeWorksheet='Sheet1';Object.assign(fixtures.target,originalTarget);
    }
  });
});

describe('Excel 原查询等待选表的停止分支',()=>{
  it.each(['close','defer','missing','file','sheet'] as const)('%s 不得读取来源或接续任务',async(mode)=>{
    const oldSheets=[...fixtures.snapshot.worksheets],oldTarget={...fixtures.target,sheets:[...fixtures.target.sheets]};
    fixtures.snapshot.worksheets=['综合票房','汇总表'].map(name=>({...oldSheets[0],name,sourceSheet:name}));fixtures.snapshot.activeWorksheet='汇总表';
    Object.assign(fixtures.target,{fileRef:Office.context.document,sheets:[{id:'source',name:'综合票房'},{id:'current',name:'汇总表'}],selected:['current']});
    vi.mocked(inspectOfficeAuthorizedTarget).mockImplementation(async(names)=>({...fixtures.target,selected:names===null?['current']:names.map(name=>fixtures.target.sheets.find(sheet=>sheet.name===name)?.id??'missing')}));
    vi.mocked(understandMessage).mockResolvedValue({kind:'needs_workbook_context',summary:'读取指定来源',provider:'model'});
    vi.mocked(checkIntent).mockResolvedValue({...toolRequestIntent,turnId:'source-negative',planningGoal:'read_only',request:{id:'q',tool:'query_table',arguments:{mode:'rows',sheets:['综合票房'],range:'B2:B4',hasHeaders:false}}});
    try{
      const view=await send('只读取「综合票房」B2:B4，B2也是数据，不修改内容。');
      await waitFor(()=>expect(view.queryByRole('region',{name:'原查询等待选表'})).not.toBeNull());
      if(mode==='defer')fireEvent.click(view.getByRole('button',{name:'稍后处理'}));
      else{
        fireEvent.click(view.getByRole('button',{name:/^选择工作表$/}));
        await waitFor(()=>expect(view.queryByRole('button',{name:'确认并继续查询'})).not.toBeNull());
        if(mode==='close')fireEvent.click(view.getByRole('button',{name:'关闭数据范围选择'}));
        else{
          if(mode!=='missing')fireEvent.click(Array.from(view.container.querySelectorAll<HTMLButtonElement>('.workbook-sheet-list button')).find(button=>button.textContent?.includes('综合票房'))!);
          if(mode==='file')fixtures.target.fileKey='other-file';
          if(mode==='sheet')fixtures.target.sheets[0]={id:'replacement',name:'综合票房'};
          fireEvent.click(view.getByRole('button',{name:'确认并继续查询'}));
          await waitFor(()=>expect(view.container.textContent).toMatch(/尚未选择来源|身份已变化|工作簿已变化|暂时无法/));
          if(mode==='missing'){
            fireEvent.click(view.getByRole('button',{name:'关闭数据范围选择'}));
            fireEvent.click(view.getByRole('button',{name:'稍后处理'}));
            await waitFor(()=>expect((view.getByRole('button',{name:'新对话'}) as HTMLButtonElement).disabled).toBe(false));
            expect(view.container.querySelector<HTMLTextAreaElement>('.composer-input-region textarea:not([readonly])')?.disabled).toBe(false);
          }
        }
      }
      expect(executeQueryTableTool).not.toHaveBeenCalled();expect(streamAssistantResponse).not.toHaveBeenCalled();expect(checkIntent).toHaveBeenCalledTimes(1);
    }finally{fixtures.snapshot.worksheets=oldSheets;fixtures.snapshot.activeWorksheet='Sheet1';Object.assign(fixtures.target,oldTarget);}
  });
});
