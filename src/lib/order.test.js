import { describe, it, expect } from 'vitest';
import { syncOrder, moveRelative, moveStep, isCustomOrder, orderForApply, movedBlocks } from './order.js';

// Three processes at rows 2, 6, 9 (ending at 11), then summary rows from 12.
const layout = {
  groups: [
    { kind: 'process', startRow: 2, endRow: 5 },
    { kind: 'process', startRow: 6, endRow: 8 },
    { kind: 'process', startRow: 9, endRow: 11 },
    { kind: 'other', startRow: 12, endRow: 12 },
  ],
};

describe('process order', () => {
  it('starts in file order, with new processes above their block or at the end', () => {
    const inserts = [{ uid: 1, at: 6 }, { uid: 2, at: 7 }, { uid: 3, at: 12 }];
    expect(syncOrder(null, layout, inserts)).toEqual(['b:2', 'n:1', 'b:6', 'b:9', 'n:3']);
  });

  it('moves by drag (before/after) and by arrow', () => {
    const o = ['b:2', 'b:6', 'b:9'];
    expect(moveRelative(o, 'b:9', 'b:2', 'before')).toEqual(['b:9', 'b:2', 'b:6']);
    expect(moveRelative(o, 'b:2', 'b:6', 'after')).toEqual(['b:6', 'b:2', 'b:9']);
    expect(moveStep(o, 'b:6', -1)).toEqual(['b:6', 'b:2', 'b:9']);
    expect(moveStep(o, 'b:2', -1)).toEqual(o);
  });

  it('keeps a custom order when processes are added or removed', () => {
    const custom = ['b:9', 'b:2', 'b:6'];
    expect(syncOrder(custom, layout, [{ uid: 4, at: 2 }])).toEqual(['b:9', 'n:4', 'b:2', 'b:6']);
    expect(syncOrder(['b:9', 'n:4', 'b:2', 'b:6'], layout, [])).toEqual(custom);
  });

  it('reports what to apply only when the order changed', () => {
    const inserts = [{ uid: 1, at: 6 }];
    const def = syncOrder(null, layout, inserts);
    expect(isCustomOrder(def, layout, inserts)).toBe(false);
    expect(orderForApply(def, layout, inserts)).toBeNull();
    const moved = moveRelative(def, 'b:9', 'b:2', 'before');
    expect(orderForApply(moved, layout, inserts)).toEqual([{ block: 9 }, { block: 2 }, { insert: 0 }, { block: 6 }]);
    expect(movedBlocks(moved, layout)).toEqual(new Set([9, 2, 6]));
    expect(movedBlocks(['b:2', 'b:9', 'b:6'], layout)).toEqual(new Set([9, 6]));
  });
});
