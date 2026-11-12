import { describe, expect, it } from 'vitest';
import { reviewViewport } from './reviewViewport';
describe('review viewport separates selection from context',()=>{
  it('keeps the title at A1 visible for B2',()=>expect(reviewViewport('B2')).toEqual({focusRow:2,focusColumn:2,topRow:1,leftColumn:1}));
  it('keeps local context for distant changes instead of resetting all views to A1',()=>{
    const view=reviewViewport('M40'); expect(view.topRow).toBe(37); expect(view.leftColumn).toBe(11);
    expect(view.focusRow).toBe(40); expect(view.focusColumn).toBe(13);
  });
});
