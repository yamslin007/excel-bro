// @vitest-environment jsdom
import {afterEach,expect,it,vi} from 'vitest';
import {cleanup,render,screen} from '@testing-library/react';
import {ResultReviewBar} from './ResultReviewBar';
afterEach(cleanup);
it.each([true,false])('missing material disables comparison in composer=%s without disabling review decisions',inComposer=>{
 const compare=vi.fn();
 render(<ResultReviewBar inComposer={inComposer} state={{phase:'reviewing',key:'recovered:op',executionId:'op',pending:false,comparing:false,notice:null,comparisonUnavailable:'执行前快照缺失或身份不符'}} title="Task" onCompare={compare} onConfirm={()=>{}} onDiscard={()=>{}}/>);
 const button=screen.getByRole('button',{name:'双视图对比'});
 expect(button.hasAttribute('disabled')).toBe(true);
 expect(screen.getByRole('button',{name:'确认全部变更'}).hasAttribute('disabled')).toBe(false);
 expect(screen.getByRole('button',{name:'放弃全部变更'}).hasAttribute('disabled')).toBe(false);
 expect(screen.getByText('执行前快照缺失或身份不符')).toBeTruthy();
 expect(compare).not.toHaveBeenCalled();
});
