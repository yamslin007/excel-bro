import { afterEach,expect,it,vi } from 'vitest';
import { retainExecutionReview } from './api';
afterEach(()=>vi.unstubAllGlobals());
it.each(['office','wps'] as const)('%s metadata decision uses exact identity and accepts a competing ledger winner',async host=>{
 const fetch=vi.fn().mockResolvedValueOnce(new Response('{}',{status:409})).mockResolvedValueOnce(new Response(JSON.stringify({operationId:'execution-one',workbookIdentity:'book-one',review:{state:'retained'}}),{status:200}));
 vi.stubGlobal('fetch',fetch);
 expect(await retainExecutionReview(host,'execution-one','book-one')).toBe('retained');
 expect(fetch.mock.calls[0][0]).toContain(`/api/${host}/executions/execution-one/review`);
 expect(JSON.parse(fetch.mock.calls[0][1].body)).toEqual({decision:'retained',workbookIdentity:'book-one'});
 expect(fetch.mock.calls[1][1]).toBeUndefined();
});
it('rejects mismatched identity or a still-pending response, without claiming success',async()=>{
 const fetch=vi.fn().mockResolvedValueOnce(new Response(JSON.stringify({operationId:'execution-one',workbookIdentity:'another-book',review:{state:'retained'}}))).mockResolvedValueOnce(new Response(JSON.stringify({operationId:'execution-one',workbookIdentity:'book-one',review:{state:'pending'}})));
 vi.stubGlobal('fetch',fetch);
 await expect(retainExecutionReview('office','execution-one','book-one')).rejects.toThrow('工作簿');
 await expect(retainExecutionReview('office','execution-one','book-one')).rejects.toThrow('尚未结束');
});
