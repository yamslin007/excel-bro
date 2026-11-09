// @vitest-environment jsdom
import { act, renderHook, waitFor } from '@testing-library/react';
import { beforeEach, describe, expect, it, vi } from 'vitest';
import { useSourceAuthorizationTask, type SourceQueryIntent, type SourceAuthorizationTask } from './useSourceAuthorizationTask';
describe('original query waiting for selection', () => {
  beforeEach(()=>localStorage.clear());
  const query:SourceQueryIntent={kind:'tool_request',provider:'model',turnId:'original-task',planningGoal:'read_only',summary:'read',confirmedPrompt:'read source',request:{id:'query',tool:'query_table',arguments:{mode:'rows',sheets:['Source'],range:'B2:B4',hasHeaders:false}}};
  it('wait/defer/open/omitted-source are zero queries; committed double click resumes exactly once',async()=>{
    const fileRef={}; let target={fileKey:'book',fileRef,name:'book',sheets:[{id:'a',name:'Source'},{id:'b',name:'Current'}],selected:['b']};
    const resume=vi.fn(async(_task:SourceAuthorizationTask,_target:unknown)=>{}); const inspect=vi.fn(async()=>target);
    const {result}=renderHook(()=>useSourceAuthorizationTask({host:'test',conversationId:'chat',inspect,resume}));
    await act(async()=>expect(await result.current.wait(query,'original question')).toBe(true));
    expect(result.current.task?.id).toBe('original-task');
    act(()=>result.current.defer()); expect(resume).not.toHaveBeenCalled();
    act(()=>result.current.show());const picker=result.current.picker()!;
    expect(await picker.beforeCommit(target)).toContain('尚未选择');expect(resume).not.toHaveBeenCalled();
    target={...target,selected:['a','b']};expect(await picker.beforeCommit(target)).toBeNull();
    act(()=>{picker.committed(target);picker.committed(target);});
    await waitFor(()=>expect(resume).toHaveBeenCalledTimes(1));
    expect(resume.mock.calls[0][0]).toMatchObject({originalPrompt:'original question',id:'original-task'});
    expect(resume.mock.calls[0][0].intent.request.arguments).toMatchObject({sheets:['Source'],range:'B2:B4'});
  });
  it('workbook replacement and conversation changes cannot acquire consent',async()=>{
    const target={fileKey:'book',fileRef:{},name:'book',sheets:[{id:'a',name:'Source'},{id:'b',name:'Current'}],selected:['b']};
    const resume=vi.fn();const {result,rerender}=renderHook(({chat})=>useSourceAuthorizationTask({host:'test',conversationId:chat,inspect:async()=>target,resume}),{initialProps:{chat:'one'}});
    await act(async()=>{await result.current.wait(query,'question');});const picker=result.current.picker()!;
    expect(await picker.beforeCommit({...target,fileRef:{},selected:['a']})).toContain('工作簿');
    rerender({chat:'two'});expect(result.current.task).toBeNull();
    expect(await picker.beforeCommit({...target,selected:['a']})).toContain('切换对话');expect(resume).not.toHaveBeenCalled();
  });
});
