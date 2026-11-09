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
  probeWpsSelection,
  loadSelectionLog,
  saveSelectionLog,
  type WpsSelectionReport,
  type WpsSelectionExpectation
} from "./wpsSelectionProbe";
import {copyTextToClipboard} from "../../excel-addin/src/utils";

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
  const [independent, setIndependent] = useState(false);
  const [reports, setReports] = useState<WpsSelectionReport[]>([]);
  const [running, setRunning] = useState(false);
  const [error, setError] = useState("");
  const [copied, setCopied] = useState(false);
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
  }, [page]);

  const trigger = () => {
    if (!independent || running) return;
    setRunning(true);
    setError("");
    setCopied(false);
    try {
      const expectation = buildExpectation();
      if (!expectation) {
        setError("无法核实当前工作簿，未触发选区。");
        return;
      }
      const report = probeWpsSelection(getWpsApplication(), page, expectation);
      const next = [...reports, report];
      setReports(next);
      if (!saveSelectionLog(storageRef.current, page, next)) setStorageAvailable(false);
    } catch (err) {
      setError(err instanceof Error ? err.message : "宿主无法核实，未触发选区。");
    } finally {
      setRunning(false);
    }
  };

  const reportText = useMemo(() => JSON.stringify({probeVersion: WPS_SELECTION_PROBE_VERSION, reports}, null, 2), [reports]);

  const latestFailure = reports[reports.length - 1]?.failure;

  const copyReport = async () => {
    if (!reports.length) return;
    setCopied(await copyTextToClipboard(reportText));
  };

  return (
    <details>
      <summary>原生选区返回探测（InputBox Type=8，仅独立测试簿）</summary>
      <p>
        {WPS_SELECTION_PROBE_VERSION} · 触发选区框后，用返回的同一个 Range 核实
        「{EXPECTED_SHEET}」{EXPECTED_ADDRESS}，归属不符/超范围/多选区一律拒绝且零读取；
        通过后直接读同一 Range 并逐格比对，报告只记匹配结果，不含原始数据行。
      </p>
      <label>
        <input type="checkbox" checked={independent} onChange={(e) => setIndependent(e.target.checked)} />
        我正在使用可丢弃的独立测试工作簿
      </label>
      <button type="button" disabled={disabled || !independent || running} onClick={trigger}>
        {running ? "等待选区确认…" : "触发选区框（InputBox Type=8）"}
      </button>
      {reports.length > 0 && (
        <button type="button" disabled={copied} onClick={copyReport}>
          {copied ? "已复制" : "复制逐次报告"}
        </button>
      )}
      {!storageAvailable && <p role="alert">诊断日志不可持久保存；本次结果仅当前页可见。</p>}
      {error && <p role="alert">{error}</p>}
      {latestFailure && (
        <p role="status">失败分类：{latestFailure.kind} · 阶段：{latestFailure.stage}；详细安全错误字段见「复制逐次报告」。</p>
      )}
      {reports.length > 0 && (
        <div role="region" aria-label="选区探测逐次结果" style={{maxHeight: "min(32vh,260px)", overflowY: "auto"}}>
          <table>
            <thead>
              <tr><th>#</th><th>结果</th><th>拒绝原因</th><th>取消</th><th>地址</th><th>表 / 簿</th><th>值形状</th><th>尝试/成功</th><th>匹配</th></tr>
            </thead>
            <tbody>
              {reports.map((r, i) => (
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
          <details>
            <summary>逐次 JSON（可复制，不含原始数据行）</summary>
            <textarea aria-label="选区探测报告" readOnly value={reportText} rows={6} onFocus={(e) => e.currentTarget.select()}
              style={{display: "block", width: "100%", boxSizing: "border-box", maxHeight: 180, overflow: "auto", resize: "none"}} />
          </details>
        </div>
      )}
      <p>
        这只证明「本机这个 WPS 版本里 InputBox Type=8 是否返回用户确认的 Range 及其归属/读取窗口」。
        未通过前不接入生产单次只读查询；持久写入 L1 身份要求不受本探测影响。
      </p>
    </details>
  );
}
