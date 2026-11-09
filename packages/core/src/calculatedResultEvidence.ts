import {queryReceiptShape,querySourceShape,type QueryReceipt,type QueryRecoveryEvidence} from "./queryRecovery";
import type { CellValue } from "./contracts";
import {parsePythonPrepareRect} from "./pythonPrepare";
import {wholeSheetEvidenceShape,type WholeSheetReadEvidence} from "./wholeSheetInput";
import {sameJsonEvidence} from "./jsonEvidence";

/** Calculation-time input receipts. Only fingerprints leave the host read adapter. */
export interface CalculatedSource {
  sheetName: string;
  range: string;
  valueFingerprint: string;
  readKind?: "range" | "worksheet-used-range";
  readEvidence?: WholeSheetReadEvidence;
}
export interface CellCopyIntent {
  version: 1;
  taskId: string;
  workbookIdentity: string;
  sourceSheet: string;
  sourceSheetId: string;
  mappings: { actionIndex: number; source: string; targetSheet: string; target: string }[];
}
export interface CalculatedResultEvidence {
  version: 1 | 2 | 3;
  queryReceipt?: QueryReceipt;
  cellCopy?: CellCopyIntent;
  resultRef: string;
  resultFingerprint: string;
  sources: CalculatedSource[];
  /** Office pending-target baseline captured before execution registration; WPS uses its recovery package. */
  targets?: CalculatedSource[];
  copyTargets?: CalculatedSource[];
}
interface Plan {
  localResultRef?: string | null;
  calculatedResultEvidence?: CalculatedResultEvidence;
  sourceDependencySheets?: string[];
  actions: readonly { type: string; sheet: string; range?: string; values?: unknown }[];
}
export const CALCULATED_EVIDENCE_MISSING = "缺少生成本次计算结果时的完整来源或结果材料，不能继续旧任务；请保留现场并重新发起计算。";
export const CALCULATED_SOURCE_CHANGED = "计算使用的来源数据已改变，不能继续旧结果；请保留现场并重新发起计算。";
export const CALCULATED_TARGET_AMBIGUOUS = "计算目标写前与预期写后的内容相同，缺少完成回执时无法判断是否执行过；已保留现场，未补记或续写。";
export class CalculatedSourceChanged extends Error {
  constructor() { super(CALCULATED_SOURCE_CHANGED); this.name = "CalculatedSourceChanged"; }
}

function fingerprint(value: unknown): string {
  const text = JSON.stringify(value);
  let hash = 0x811c9dc5;
  for (let i = 0; i < text.length; i++) hash = Math.imul(hash ^ text.charCodeAt(i), 0x01000193) >>> 0;
  return `calc:v1:${hash.toString(16).padStart(8, "0")}`;
}
function matrixWire(values: CellValue[][]): unknown {
  return values.map(row=>row.map(value=>{
    if(value===null) return ["null"];
    if(typeof value==="boolean") return ["b",value];
    if(typeof value==="number") {
      const bytes=new Uint8Array(8); new DataView(bytes.buffer).setFloat64(0,value===0?0:value);
      return ["n",Array.from(bytes,b=>b.toString(16).padStart(2,"0")).join("")];
    }
    return ["s",value];
  }));
}
export const calculatedInputFingerprint = (values: CellValue[][]): string => fingerprint(matrixWire(values));
export const calculatedOutputFingerprint = (plan: Pick<Plan, "actions">): string =>
  fingerprint(plan.actions.map(a => [a.type, a.sheet, a.range, Array.isArray(a.values) ? matrixWire(a.values) : null]));

const reads = new Map<string, { sources: CalculatedSource[]; invalid: boolean }>();
const queries=new Map<string,QueryRecoveryEvidence[]>();
export function recordQueryInputs(taskId:string,evidence:QueryRecoveryEvidence):void {
  queries.set(taskId,[...(queries.get(taskId)??[]),JSON.parse(JSON.stringify(evidence))].slice(-32));
  while(queries.size>32)queries.delete(queries.keys().next().value!);
}
export function resetCalculatedReads(): void { reads.clear();queries.clear(); }
export function invalidateCalculatedReads(taskId: string): void {
  const old = reads.get(taskId);
  reads.set(taskId, { sources: old?.sources ?? [], invalid: true });
  trim();
}
function trim(): void { while (reads.size > 32) reads.delete(reads.keys().next().value!); }
/** Call after a successful range/complete-UsedRange prepare, using the exact returned matrices. */
export function recordCalculatedInputs(taskId: string, sources: readonly { sheet: string; range: string }[],
  blocks: readonly { sourceIndex: number; values: CellValue[][]; readEvidence?: WholeSheetReadEvidence }[]): void {
  const entry = reads.get(taskId) ?? { sources: [], invalid: false };
  if (blocks.length !== sources.length) entry.invalid = true;
  for (const block of blocks) {
    const source = sources[block.sourceIndex];
    if (!source) { entry.invalid = true; continue; }
    if(source.range==="used" ? !wholeSheetEvidenceShape(block.readEvidence)||block.readEvidence.kind!=="worksheet-used-range" : block.readEvidence!=null) {entry.invalid=true;continue;}
    const item:CalculatedSource = { sheetName: source.sheet, range: block.readEvidence?.range ?? source.range,
      valueFingerprint: calculatedInputFingerprint(block.values),
      ...(block.readEvidence ? {readKind:"worksheet-used-range",readEvidence:{...block.readEvidence}} : {}) };
    const old = entry.sources.find(s => s.sheetName === item.sheetName && s.range === item.range);
    // Two versions used in one turn cannot be represented by one historical baseline.
    if (old && (old.valueFingerprint !== item.valueFingerprint || !sameJsonEvidence(old.readEvidence,item.readEvidence))) entry.invalid = true;
    if (!old) entry.sources.push(item);
  }
  reads.delete(taskId); reads.set(taskId, entry); trim();
}
/** Strip remote claims; only locally witnessed reads can mint this receipt. */
export function attestCalculatedResult<T extends Plan>(plan: T, taskId: string): T {
  const next = { ...plan }; delete next.calculatedResultEvidence;
  const entry = reads.get(taskId);
  const receipt = plan.calculatedResultEvidence;
  if(receipt?.version===3) {
    const local=queries.get(taskId)?.find(q=>sameJsonEvidence(q.queryReceipt,receipt.queryReceipt)&&sameJsonEvidence(q.sources,receipt.sources));
    if(local&& !calculatedEvidenceIssue(plan))next.calculatedResultEvidence=JSON.parse(JSON.stringify(receipt));
    return next;
  }
  // The trusted coordinator identifies the exact handles used by this result.
  // Turn-level sheet names or a later prepare cannot fill a historical gap.
  if (!plan.localResultRef || !entry || entry.invalid || !calculatedEvidenceShape(receipt) ||
      receipt.sources.some(s=>!entry.sources.some(read=>read.sheetName===s.sheetName && read.range===s.range && read.valueFingerprint===s.valueFingerprint &&
        (read.readKind??"range")===(s.readKind??"range") && sameJsonEvidence(read.readEvidence??null,s.readEvidence??null)))) return next;
  next.calculatedResultEvidence = { version:receipt.version,resultRef:receipt.resultRef,resultFingerprint:receipt.resultFingerprint,
    sources: receipt.sources.map(s=>({sheetName:s.sheetName,range:s.range,valueFingerprint:s.valueFingerprint,
      ...(receipt.version===2?{readKind:s.readKind,...(s.readEvidence?{readEvidence:{...s.readEvidence}}:{})}:{} )})) };
  if (calculatedEvidenceIssue(next)) delete next.calculatedResultEvidence;
  return next;
}
function sourceShape(s:CalculatedSource,version:1|2|3|"target"):boolean {
  return Boolean(s && Object.keys(s).every(k => ["sheetName", "range", "valueFingerprint","readKind","readEvidence"].includes(k)) &&
    typeof s.sheetName === "string" && s.sheetName.length > 0 && s.sheetName.length <= 31 &&
    typeof s.range === "string" && parsePythonPrepareRect(s.range.replaceAll("$", "")) !== null &&
    /^calc:v1:[0-9a-f]{8}$/.test(s.valueFingerprint) && (version===3 ? querySourceShape(s) : version===2
      ? (s.readKind==="range" ? s.readEvidence==null : s.readKind==="worksheet-used-range"&&wholeSheetEvidenceShape(s.readEvidence)&&s.readEvidence.kind==="worksheet-used-range"&&s.readEvidence.range===s.range)
      : s.readKind==null && s.readEvidence==null));
}
export function cellCopyIntentShape(value: unknown): value is CellCopyIntent {
  const v=value as CellCopyIntent;
  const address=(a:unknown)=>typeof a==="string" && /^[A-Z]{1,3}[1-9][0-9]*$/.test(a) && parsePythonPrepareRect(a)!==null;
  return Boolean(v && Object.keys(v).every(k=>["version","taskId","workbookIdentity","sourceSheet","sourceSheetId","mappings"].includes(k)) &&
    v.version===1 && [v.taskId,v.workbookIdentity,v.sourceSheet,v.sourceSheetId].every(s=>typeof s==="string"&&s.length>0) &&
    Array.isArray(v.mappings) && v.mappings.length>0 && v.mappings.length<=500 && v.mappings.every((m,i)=>m &&
    Object.keys(m).every(k=>["actionIndex","source","targetSheet","target"].includes(k)) && m.actionIndex===i && address(m.source) && address(m.target) && typeof m.targetSheet==="string"&&m.targetSheet.length>0) &&
    new Set(v.mappings.map(m=>`${m.targetSheet}!${m.target}`)).size===v.mappings.length);
}
export function calculatedEvidenceShape(value: unknown): value is CalculatedResultEvidence {
  const e = value as CalculatedResultEvidence;
  return Boolean(e && Object.keys(e).every(k => ["version", "resultRef", "resultFingerprint", "sources", "targets","copyTargets","queryReceipt","cellCopy"].includes(k)) &&
    (e.cellCopy == null || cellCopyIntentShape(e.cellCopy) && e.version===3 && e.sources?.length===1 &&
      e.sources[0].sheetName===e.cellCopy.sourceSheet && e.sources[0].readEvidence?.kind==="fixed-range" &&
      e.sources[0].readEvidence?.sheetIdentity===e.cellCopy.sourceSheetId && e.sources[0].readEvidence?.workbookIdentity===e.cellCopy.workbookIdentity) && [1,2,3].includes(e.version) && (e.version===3?queryReceiptShape(e.queryReceipt):e.queryReceipt==null) && typeof e.resultRef === "string" && e.resultRef.length > 0 && e.resultRef.length <= 200 &&
    /^calc:v1:[0-9a-f]{8}$/.test(e.resultFingerprint) && Array.isArray(e.sources) && e.sources.length > 0 && e.sources.length <= 500 &&
    (e.version!==3||e.sources.length===1) && e.sources.every(s=>sourceShape(s,e.version)) && (e.version!==2||e.sources.some(s=>s.readKind==="worksheet-used-range")) &&
    (e.copyTargets == null || (Array.isArray(e.copyTargets) && e.copyTargets.length>0 && e.copyTargets.length<=500 && e.copyTargets.every(s=>sourceShape(s,"target")))) &&
    (e.targets == null || (Array.isArray(e.targets) && e.targets.length > 0 && e.targets.length <= 500 &&
      e.targets.every(s=>sourceShape(s,"target")))));
}
export function calculatedEvidenceIssue(plan: Plan, authorized?: readonly string[]): string | null {
  const e = plan.calculatedResultEvidence;
  if (!calculatedEvidenceShape(e) || (plan.localResultRef && e.resultRef !== plan.localResultRef) || !plan.actions.length ||
      plan.actions.some(a => a.type !== "writeValues" || !a.range || !Array.isArray(a.values) || !a.values.length ||
        a.values.some(row=>!Array.isArray(row) || !row.length || row.some(v=>v!==null && typeof v!=="string" && typeof v!=="boolean" && !(typeof v==="number" && Number.isFinite(v))))))
    return CALCULATED_EVIDENCE_MISSING;
  if (e.resultFingerprint !== calculatedOutputFingerprint(plan)) return CALCULATED_EVIDENCE_MISSING;
  const names = new Set(e.sources.map(s => s.sheetName));
  const rects = plan.actions.map(a=>parsePythonPrepareRect(a.range!.replaceAll("$", "")));
  if (rects.some(r=>!r) || rects.some((r,i)=>rects.some((s,j)=>j<i && plan.actions[i].sheet===plan.actions[j].sheet &&
      r!.r1<=s!.r2 && s!.r1<=r!.r2 && r!.c1<=s!.c2 && s!.c1<=r!.c2))) return CALCULATED_EVIDENCE_MISSING;
  if (!plan.sourceDependencySheets?.length || plan.sourceDependencySheets.some(s => !names.has(s)) ||
      [...names].some(s => !plan.sourceDependencySheets!.includes(s)) ||
      plan.actions.some(a => names.has(a.sheet)) ||
      (authorized && [...names, ...plan.actions.map(a => a.sheet)].some(s => !authorized.includes(s))))
    return CALCULATED_EVIDENCE_MISSING;
  return null;
}
export async function verifyCalculatedSources(plan: Plan, authorized: readonly string[],
  read: (sources: { sheet: string; range: string; captureIdentity?:boolean }[]) => Promise<readonly { sourceIndex: number; values: CellValue[][];readEvidence?:WholeSheetReadEvidence }[]>): Promise<void> {
  const issue = calculatedEvidenceIssue(plan, authorized);
  if (issue) throw new Error(issue);
  const sources = plan.calculatedResultEvidence!.sources;
  const blocks = await read(sources.map(s => ({ sheet: s.sheetName, range: s.readKind==="worksheet-used-range"?"used":s.range,...(s.readEvidence?.kind==="fixed-range"?{captureIdentity:true}:{}) })));
  if (blocks.length !== sources.length || sources.some((s, i) => {
    const matches = blocks.filter(b => b.sourceIndex === i);
    return matches.length !== 1 || calculatedInputFingerprint(matches[0].values) !== s.valueFingerprint ||
      (s.readEvidence&&!sameJsonEvidence(matches[0].readEvidence,s.readEvidence));
  })) throw new CalculatedSourceChanged();
}
