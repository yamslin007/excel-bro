import capabilities from '../../../../config/capabilities.json';

/** Local-only display evidence; never sent to the model or used as undo material. */
type Entry<T> = { version: 1; host: string; identity: string; executionId: string; sheets: string[]; before: T };
type FirstWriteEntry<T> = { version: 2; phase: 'before-first-write'; host: string; identity: string; executionId: string; sheets: string[]; planId: string; before: T; digest: string };
async function digest(value: unknown): Promise<string> {
  const bytes = await crypto.subtle.digest('SHA-256', new TextEncoder().encode(JSON.stringify(value)));
  return Array.from(new Uint8Array(bytes), x => x.toString(16).padStart(2, '0')).join('');
}
export function completeOfficeBefore(before: unknown, authorized: readonly string[]): boolean {
  if (!before || typeof before !== 'object' || 'comparisonUnavailable' in before) return false;
  const sheets = 'sheets' in before ? (before as {sheets:unknown}).sheets : [before];
  if (!Array.isArray(sheets) || !sheets.length) return false;
  const names = new Set<string>();
  return sheets.every((s: any) => {
    if (!s || typeof s.id !== 'string' || !s.id || !authorized.includes(s.name) || names.has(s.name)) return false;
    names.add(s.name);
    const rows=s.values?.length, cols=s.values?.[0]?.length;
    return rows>0 && cols>0 && typeof s.address==='string' && s.address.length>0 &&
      ['values','formulas','numberFormat','properties'].every(k=>Array.isArray(s[k]) && s[k].length===rows && s[k].every((r:unknown)=>Array.isArray(r)&&r.length===cols)) &&
      Array.isArray(s.rowHeights)&&s.rowHeights.length===rows&&s.rowHeights.every(Number.isFinite)&&
      Array.isArray(s.columnWidths)&&s.columnWidths.length===cols&&s.columnWidths.every(Number.isFinite);
  });
}
/** Add-only: a later execution stage must never replace the first before-image. */
export async function saveReviewBeforeFirstWrite<T>(identity:string, executionId:string, sheets:readonly string[], planId:string, before:T):Promise<boolean> {
  try {
    if(!identity||!executionId||!planId||!completeOfficeBefore(before,sheets))return false;
    const payload={version:2 as const,phase:'before-first-write' as const,host:'office',identity,executionId,sheets:[...sheets].sort(),planId,before};
    const entry:FirstWriteEntry<T>={...payload,digest:await digest(payload)};
    if(new TextEncoder().encode(JSON.stringify(entry)).length>capabilities.excelNativeComparison.maxBytes)return false;
    await access('readwrite',store=>store.add(entry,key('office',identity,executionId)));
    return true;
  }catch{return false;}
}
const key = (host: string, identity: string, executionId: string) => JSON.stringify([host, identity, executionId]);
async function access<T>(mode: IDBTransactionMode, action: (store: IDBObjectStore) => IDBRequest<T>): Promise<T> {
  if (typeof indexedDB === 'undefined') throw new Error('本机快照存储不可用');
  const db = await new Promise<IDBDatabase>((resolve, reject) => {
    const request = indexedDB.open('excel_bro_review_before', 1);
    let blocked = false;
    request.onupgradeneeded = () => request.result.createObjectStore('snapshots');
    request.onblocked = () => { blocked = true; reject(new Error('本机快照存储被另一窗口占用')); };
    request.onsuccess = () => { if (blocked) request.result.close(); else resolve(request.result); };
    request.onerror = () => reject(request.error);
  });
  return new Promise((resolve, reject) => {
    const tx = db.transaction('snapshots', mode);
    const request = action(tx.objectStore('snapshots'));
    tx.oncomplete = () => { db.close(); resolve(request.result); };
    tx.onerror = tx.onabort = () => { db.close(); reject(tx.error ?? new Error('本机快照读写失败')); };
  });
}
export async function saveReviewBefore<T>(host: string, identity: string, executionId: string, sheets: readonly string[], before: T): Promise<boolean> {
  if(host==='office')return false; // Whole before-images use the pre-write, add-only entry point.
  try {
    const entry: Entry<T> = { version: 1, host, identity, executionId, sheets: [...sheets].sort(), before };
    if (new TextEncoder().encode(JSON.stringify(entry)).length > capabilities.excelNativeComparison.maxBytes) return false;
    await access('readwrite', store => host==='wps' ? store.add(entry, key(host, identity, executionId)) : store.put(entry, key(host, identity, executionId)));
    return true;
  } catch { return false; }
}
export async function loadReviewBefore<T>(host: string, identity: string, executionId: string, sheets: readonly string[], planId?:string): Promise<T | null> {
  try {
    if(host==='office'){
      const entry=await access('readonly',store=>store.get(key(host,identity,executionId))) as FirstWriteEntry<T>|undefined;
      if(!entry||entry.version!==2||entry.phase!=='before-first-write'||!planId||entry.planId!==planId||entry.host!==host||entry.identity!==identity||entry.executionId!==executionId||JSON.stringify(entry.sheets)!==JSON.stringify([...sheets].sort())||!completeOfficeBefore(entry.before,sheets))return null;
      const {digest:stored,...payload}=entry;
      return stored===await digest(payload)?entry.before:null;
    }
    const entry = await access('readonly', store => store.get(key(host, identity, executionId))) as Entry<T> | undefined;
    return entry?.version === 1 && entry.host === host && entry.identity === identity && entry.executionId === executionId &&
      JSON.stringify(entry.sheets) === JSON.stringify([...sheets].sort()) ? entry.before : null;
  } catch { return null; }
}
export async function deleteReviewBefore(host: string, identity: string, executionId: string): Promise<void> {
  await access('readwrite', store => store.delete(key(host, identity, executionId)));
}
