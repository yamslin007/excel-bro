/**
 * WPS 原生选区返回能力 · 开发诊断（内嵌「来源读取诊断」折叠区）。
 *
 * 这是「确认内完成读取」候选路径的最小能力验证入口，不是生产功能：
 *   - 点「触发选区框」才调用 `Application.InputBox(..., Type=8)`；
 *   - 用户用鼠标框选后，先核实返回 Range 的簿/表/单一区域/准确地址，
 *     归属不可核实、错簿、错表、超范围、多选区一律拒绝（零值读取）；
 *   - 归属通过后**直接读同一个 Range**，逐格比对夹具期望值，只记匹配结果；
 *   - 逐次记录：返回类型、取消、归属、值形状、getter 尝试/成功次数；
 *   - 不写单元格、不接续原任务、不记录原始数据行。
 *
 * 必须在独立测试簿上使用：先勾选"独立测试簿确认"，否则按钮禁用。
 * 日志按窗格实例分片，双页面交错不互相覆盖。
 */
import {useEffect, useMemo, useRef, useState} from "react";
import {getWpsApplication} from "./wpsHost";
import {
  WPS_SELECTION_PROBE_VERSION,
  loadSelectionLog,
  type WpsSelectionReport,
  type WpsSelectionExpectation
} from "./wpsSelectionProbe";
import {WpsSelectionAttempt, selectionAttemptEvents, assessSelectionAttempt, recordSelectionPageOpen, selectionDiagnosticId} from "./wpsSelectionAttempt";
import {copyTextToClipboard} from "../../excel-addin/src/utils";
import {loadWpsReadonlySelectionAudit} from './wpsReadonlySelectionAudit';

const EXPECTED_VALUES = [[17.125], [-28.75], [309.5]];
const EXPECTED_SHEET = "综合票房";
const EXPECTED_ADDRESS = "$B$2:$B$4";

let diagnosticPageSequence = 0;
function diagnosticPageTag(): string {
  // 本地日志标签，仅用于区分窗格实例，不是授权/身份/token。
  try {
    const uuid = globalThis.crypto?.randomUUID?.();
    if (uuid) return uuid;
  } catch {
    // 旧 WebView 无 randomUUID。
  }
  return `selection-${Date.now()}-${++diagnosticPageSequence}-${Math.floor(Math.random() * 0x100000000).toString(16)}`;
}

function currentWorkbookName(): string {
  try {
    const workbook = getWpsApplication().ActiveWorkbook;
    if (workbook?.Name) return String(workbook.Name);
  } catch {
    // 读不到簿名则不触发（面板按钮据此禁用）。
  }
  return "";
}

function buildExpectation(): WpsSelectionExpectation | null {
  const workbookName = currentWorkbookName();
  if (!workbookName) return null;
  return {
    workbookName,
    sheetName: EXPECTED_SHEET,
    address: EXPECTED_ADDRESS,
    rows: 3,
    columns: 1,
    expectedValues: EXPECTED_VALUES
  };
}

const OUTCOME_TEXT: Record<WpsSelectionReport["outcome"], string> = {
  "awaiting-read": "等待读取停点",
  "returned-range": "返回选区",
  rejected: "已拒绝",
  canceled: "已取消",
  "host-unavailable": "宿主不可用",
  "unexpected-return": "意外返回"
};

const REJECT_TEXT: Record<string, string> = {
  "wrong-workbook": "错簿",
  "wrong-sheet": "错表",
  "address-mismatch": "地址不符",
  "multi-area": "多选区",
  "identity-unresolvable": "归属不可核实"
};

export function WpsSelectionProbePanel({disabled}: {disabled: boolean}) {
  const page = useMemo(diagnosticPageTag, []);
  const run = useMemo(selectionDiagnosticId, []);
  const liveAttempt = useRef<WpsSelectionAttempt | null>(null);
  const [tick, setTick] = useState(0);
  const [independent, setIndependent] = useState(false);
  const [reports, setReports] = useState<WpsSelectionReport[]>([]);
  const [running, setRunning] = useState(false);
  const [error, setError] = useState("");
  const [copyStatus, setCopyStatus] = useState<"idle"|"copying"|"copied"|"failed">("idle");
  const copyInProgress = useRef(false);
  const [storageAvailable, setStorageAvailable] = useState(true);
  const storageRef = useRef<Storage | undefined>(undefined);

  useEffect(() => {
    let storage: Storage | undefined;
    try {
      storage = window.localStorage;
    } catch {
      setStorageAvailable(false);
    }
    storageRef.current = storage;
    setReports(loadSelectionLog(storage, page));
    recordSelectionPageOpen(storage, page, run);
    setTick(value => value+1);
    const invalidate = () => liveAttempt.current?.dispose("pagehide");
    window.addEventListener("pagehide", invalidate);
    return () => {window.removeEventListener("pagehide", invalidate); liveAttempt.current?.dispose("panel-unmounted");};
  }, [page, run]);

  const trigger = () => {
    if (!independent || running || liveAttempt.current?.awaitingRead) return;
    setRunning(true);
    setError("");
    setCopyStatus("idle");
    try {
      const expectation = buildExpectation();
      if (!expectation) {
        setError("无法核实当前工作簿，未触发选区。");
        return;
      }
      const attempt = new WpsSelectionAttempt({storage:storageRef.current, page, run, changed:() => setTick(value => value+1)});
      liveAttempt.current = attempt;
      attempt.begin(getWpsApplication(), expectation);
      if (!attempt.evidenceAvailable)
        setStorageAvailable(false);
    } catch (err) {
      setError(err instanceof Error ? err.message : "宿主无法核实，未触发选区。");
    } finally {
      setRunning(false);
    }
  };

  const events = useMemo(() => {
    try { return selectionAttemptEvents(storageRef.current); } catch { return []; }
  }, [tick, page]);
  const attempts = [...new Set(events.filter(event => event.kind === "started").map(event => event.attempt))]
    .map(attempt => ({attempt,...assessSelectionAttempt(events,attempt)}));
  const journalReports = new Map<string,WpsSelectionReport>();
  for (const event of events) if (event.report) journalReports.set(event.attempt,event.report);
  const visibleReports = [...reports,...journalReports.values()];
  const reportText = JSON.stringify({probeVersion: WPS_SELECTION_PROBE_VERSION, run, page,
    continuity:"unverified", callCountScope:"probe-only", reports:visibleReports, attempts, events,
    normalPanelReadAudit: loadWpsReadonlySelectionAudit(storageRef.current)}, null, 2);

  const latestFailure = visibleReports[visibleReports.length - 1]?.failure;

  const copyReport = async () => {
    if (copyInProgress.current || (!visibleReports.length && !events.length)) return;
    copyInProgress.current = true;
    setCopyStatus("copying");
    try {
      // Export current persisted keys, including terminal events received since the last copy.
      let fresh: ReturnType<typeof selectionAttemptEvents>;
      try { fresh = selectionAttemptEvents(storageRef.current); }
      catch { setStorageAvailable(false); setError("无法读取完整逐次证据；结论未知。未重新触发读取。"); setCopyStatus("failed"); return; }
      const latest = new Map<string,WpsSelectionReport>();
      for (const event of fresh) if (event.report) latest.set(event.attempt,event.report);
      const summary = [...new Set(fresh.filter(event => event.kind === "started").map(event => event.attempt))]
        .map(attempt => ({attempt,...assessSelectionAttempt(fresh,attempt)}));
      const ok = await copyTextToClipboard(JSON.stringify({probeVersion:WPS_SELECTION_PROBE_VERSION,run,page,
        continuity:"unverified",callCountScope:"probe-only",reports:[...reports,...latest.values()],attempts:summary,events:fresh,
        normalPanelReadAudit: loadWpsReadonlySelectionAudit(storageRef.current)},null,2));
      setCopyStatus(ok ? "copied" : "failed");
    } catch { setCopyStatus("failed"); }
    finally { copyInProgress.current = false; setTick(value => value+1); }
  };

  return (
    <details>
      <summary>原生选区返回探测（InputBox Type=8，仅独立测试簿）</summary>
      <p>
        {WPS_SELECTION_PROBE_VERSION} · 触发选区框后，用返回的同一个 Range 核实
        「{EXPECTED_SHEET}」{EXPECTED_ADDRESS}，归属不符/超范围/多选区一律拒绝且零读取；
        通过后停在读取前，显式点击后才读同一 Range 并逐格比对，报告只记匹配结果，不含原始数据行。
      </p>
      <label>
        <input type="checkbox" checked={independent} onChange={(e) => setIndependent(e.target.checked)} />
        我正在使用可丢弃的独立测试工作簿
      </label>
      <button type="button" disabled={disabled || !independent || running || Boolean(liveAttempt.current?.awaitingRead)} onClick={trigger}>
        {running ? "等待选区确认…" : "触发选区框（InputBox Type=8）"}
      </button>
      {liveAttempt.current?.awaitingRead && <div role="status" aria-label="读取前停点">
        选区已返回，尚未读取值。可在独立测试中刷新窗格或替换来源，旧读取应失效。
        <button type="button" disabled={disabled} onClick={() => {liveAttempt.current?.release();setTick(value => value+1);}}>完成本次探针读取（一次）</button>
        <button type="button" onClick={() => {liveAttempt.current?.invalidate("user-stopped-at-checkpoint");setTick(value => value+1);}}>结束本次探针（不读取）</button>
      </div>}
      {(visibleReports.length > 0 || events.length > 0) && (
        <div>
          <button type="button" disabled={copyStatus === "copying"} onClick={copyReport}>复制逐次报告</button>
          {copyStatus !== "idle" && <span role="status">{copyStatus === "copying" ? "正在复制…" : copyStatus === "copied" ? "已复制最新报告，可再次复制" : "复制未成功；点击下方报告文本后按 Ctrl+C。"}</span>}
          <p>报告文本（点击后自动全选，不含原始数据行）</p>
            <textarea aria-label="选区探测报告" readOnly value={reportText} rows={6} onFocus={(e) => e.currentTarget.select()}
              style={{display: "block", width: "100%", boxSizing: "border-box", maxHeight: 180, overflow: "auto", resize: "none"}} />
        </div>
      )}
      {!storageAvailable && <p role="alert">诊断日志不可持久保存；本次结果仅当前页可见。</p>}
      {error && <p role="alert">{error}</p>}
      {latestFailure && (
        <p role="status">失败分类：{latestFailure.kind} · 阶段：{latestFailure.stage}；详细安全错误字段见「复制逐次报告」。</p>
      )}
      {visibleReports.length > 0 && (
        <div role="region" aria-label="选区探测逐次结果" style={{maxHeight: "min(32vh,260px)", overflowY: "auto"}}>
          <table>
            <thead>
              <tr><th>#</th><th>结果</th><th>拒绝原因</th><th>取消</th><th>地址</th><th>表 / 簿</th><th>值形状</th><th>尝试/成功</th><th>匹配</th></tr>
            </thead>
            <tbody>
              {visibleReports.map((r, i) => (
                <tr key={i}>
                  <td>{i + 1}</td>
                  <td>{OUTCOME_TEXT[r.outcome]}</td>
                  <td>{r.rejectReason ? REJECT_TEXT[r.rejectReason] ?? r.rejectReason : "—"}</td>
                  <td>{r.canceled === true ? "是" : r.canceled === false ? "否" : "—"}</td>
                  <td>{r.range?.address ?? "—"}</td>
                  <td>{(r.range?.sheetName ?? "—") + " / " + (r.range?.workbookName ?? "—")}</td>
                  <td>{r.range?.valueShape ? `${r.range.valueShape.rows}×${r.range.valueShape.columns}` : "—"}</td>
                  <td>{r.range ? `${r.range.valueAttempts}/${r.range.valueSuccesses}` : "—"}</td>
                  <td>{r.range?.matchResult ?? "—"}</td>
                </tr>
              ))}
            </tbody>
          </table>

        </div>
      )}
      <p>
        这只证明「本机这个 WPS 版本里 InputBox Type=8 是否返回用户确认的 Range 及其归属/读取窗口」。
        未通过前不接入生产单次只读查询；持久写入 L1 身份要求不受本探测影响。
      </p>
    </details>
  );
}
