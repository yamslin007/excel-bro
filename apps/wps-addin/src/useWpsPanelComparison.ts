import {useEffect,useState} from 'react';
import type {ResultReview,ResultReviewReceipt,ResultReviewState} from '@excel-bro/core/resultReview';
import {getWpsApplication} from './wpsHost';
import {TASK_PANE_STORAGE_KEY} from './wpsReviewPaneLease';

/** Keep the ordinary pane visible. Only its chat content is collapsed by React. */
export function useWpsPanelComparison<B,R extends ResultReviewReceipt,M,C>(
  review:ResultReview<B,R,M,C>,state:ResultReviewState
) {
  const [stripIssue,setIssue]=useState<string>();
  useEffect(()=>setIssue(undefined),[state.key]);
  function paneClaim() {
    const app=getWpsApplication(),id=app.PluginStorage.getItem(TASK_PANE_STORAGE_KEY);
    if((typeof id!=='string'&&typeof id!=='number')||window.location.hash!=='#/taskpane')
      throw new Error('无法核实当前 WPS 审阅面板。');
    const pane=app.GetTaskPane(id);
    if(!pane?.Visible||String(pane.ID)!==String(id)) throw new Error('WPS 审阅面板已变化。');
    return String(id);
  }
  async function compare(sheet?:string) {
    const snapshot=review.getSnapshot();
    if(!snapshot.key||snapshot.phase!=='reviewing'||snapshot.pending)return false;
    setIssue(undefined);
    try {
      const id=paneClaim();
      const opened=await review.compare(snapshot.key,sheet);
      if(paneClaim()!==id)throw new Error('WPS 审阅面板归属已变化。');
      return opened;
    } catch(error) {setIssue(error instanceof Error?error.message:'未能打开对比，原审阅已保留。');return false;}
  }
  async function exit() {
    const snapshot=review.getSnapshot();
    if(!snapshot.key||snapshot.phase!=='reviewing'||snapshot.pending)return false;
    try {
      paneClaim();
      return await review.exitComparison(snapshot.key);
    } catch(error) {setIssue(error instanceof Error?error.message:'未能退出，原审阅和副本已保留。');return false;}
  }
  return {compare,exit,stripIssue,comparing:state.phase==='reviewing'&&state.comparing,hostHidden:false};
}
