import type { CompactPane } from '../../excel-addin/src/hooks/useCompactComparison';
import type { NativeReviewStripSession } from '../../excel-addin/src/contracts';
import { runNativeReviewStrip } from '../../excel-addin/src/nativeReviewStrip';
import { getWpsApplication } from './wpsHost';
import { wpsComparisonStripWindows, type WpsNativeComparison } from './wpsNativeComparison';
import { TASK_PANE_STORAGE_KEY } from './wpsReviewPaneLease';
import capabilities from '../../../config/capabilities.json';
import {nativeComparisonContext,reportNativeComparisonSheet,consumeNativeMountReady} from './wpsNativeSession';

export const compactWpsReviewPane: CompactPane<WpsNativeComparison> = async (exit, copy, fallback) => {
  const app = getWpsApplication();
  const paneId = app.PluginStorage.getItem(TASK_PANE_STORAGE_KEY);
  if (!copy || (typeof paneId !== 'string' && typeof paneId !== 'number')) throw new Error('无法核实当前 WPS 审阅面板。');
  const pane = app.GetTaskPane(paneId);
  if (!pane?.Visible || String(pane.ID) !== String(paneId) || window.location.hash !== '#/taskpane')
    throw new Error('无法核实当前 WPS 审阅面板。');
  const claimedPaneId = String(pane.ID);
  const native=nativeComparisonContext(copy);
  if (native) {
    let failure: string | undefined;
    let openedReady=consumeNativeMountReady(copy);
    return runNativeReviewStrip({
      read:async()=>{
        try {
          if(openedReady){openedReady=false;return 'ready';}
          const result=await native.client.call('readComparison'),state=result.state;
          if (!['ready','exit_requested','closed','expired','unavailable'].includes(state)) throw new Error('原生条状态不可核实。');
          if(result.comparisonSheet&&(state==='ready'||state==='exit_requested'))reportNativeComparisonSheet(copy,result.comparisonSheet);
          return state as NativeReviewStripSession['state'];
        } catch (error) { failure=error instanceof Error?error.message:'原生对比条校验失败。'; throw error; }
      },
      close:async()=>{await native.client.call('hideComparison');},
      hide:async()=>{pane.Visible=false;if(pane.Visible!==false) throw new Error('WPS 未收起聊天面板。');},
      show:async()=>{pane.Visible=true;},
      verifyViewport:async()=>{
        if(copy.plan.actions.length>1){
          // This operation proves the full held pair/results/viewport before
          // acknowledging navigation. Do not precede it with the same proof.
          const configured=await native.client.call('configureComparison');
          if(configured.state!=='ready')throw new Error('多表对比导航未就绪。');
        }else{
          const state=(await native.client.call('readComparison')).state;
          if(state!=='ready'&&state!=='exit_requested')throw new Error('收起侧栏后无法核实原生窄条和网格。');
        }
      }
    },exit,() => {
      fallback(failure ?? '原生对比条已停止，已恢复审阅面板。');
      // The native host cleanup alone cannot settle ResultReview.comparing.
      // Use the existing retained-copy exit path; failed identity/connection
      // checks remain a visible stop instead of manufacturing an exit receipt.
      void exit().catch(() => {});
    });
  }
  const pair = wpsComparisonStripWindows(app, copy);
  const addin = app.COMAddIns?.Item('ExcelBro.ReviewStrip.Connect');
  if (!addin) throw new Error('WPS 未提供原生对比条组件入口，审阅面板和副本已保留。');
  if (!addin.Connect) addin.Connect = true;
  const component = addin.Object;
  if (!component || component.ProtocolVersion !== 1) throw new Error('WPS 原生对比条未安装或版本不符。');
  if (component.FactoryReady !== true) throw new Error('WPS 原生对比条尚未就绪，审阅面板和副本已保留。');
  const session = crypto.randomUUID();
  const opened = component.OpenComparison(pair.before, pair.after, session, capabilities.nativeReviewStrip.heightPoints,
    capabilities.nativeReviewStrip.leaseSeconds);
  if (opened !== 'ready') throw new Error('WPS 未确认原生顶部对比条就绪。');
  function currentPane() {
    const current = app.GetTaskPane(paneId as string | number);
    if (!current || String(current.ID) !== claimedPaneId || String(app.PluginStorage.getItem(TASK_PANE_STORAGE_KEY)) !== String(paneId))
      throw new Error('WPS 审阅面板归属已变化。');
    return current;
  }
  return runNativeReviewStrip({
    read: async () => {
      currentPane();
      wpsComparisonStripWindows(app, copy);
      const state = component.ReadState(session);
      if (!['ready', 'exit_requested', 'closed', 'expired', 'unavailable'].includes(state)) throw new Error('WPS 原生对比条返回了未知状态。');
      return state as NativeReviewStripSession['state'];
    },
    close: async () => { component.CloseComparison(session); },
    hide: async () => { const live = currentPane(); live.Visible = false; if (live.Visible !== false) throw new Error('WPS 未收起聊天面板。'); },
    show: async () => { currentPane().Visible = true; },
    // The native viewport slot reserves space; do not re-run CompareSideBySide or reset scroll.
    verifyViewport: async () => { wpsComparisonStripWindows(app, copy); }
  }, exit, fallback);
};
