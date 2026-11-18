import {useState} from 'react';
import {copyFormatCheckpointReport, formatCheckpointAvailable} from '../excelFormatPhaseTrace';
/** Only the explicitly configured independent acceptance workbook sees this read-only control. */
export function FormatTraceCheckpoint() {
  const [state, setState] = useState('记录保存状态采样');
  if (!formatCheckpointAvailable()) return null;
  return <button type="button" style={{position:'absolute',top:4,right:8,zIndex:100,
    minHeight:28,padding:'4px 10px',fontSize:12,background:'#fff',border:'1px solid #b9cabe',borderRadius:4}}
    onClick={async () => {
    setState('正在采样');
    const report = await copyFormatCheckpointReport();
    setState(report ? '采样已记录（以证据文件为准）' : '采样未观测');
  }}>{state}</button>;
}
