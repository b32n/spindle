import { combine, median, type Reading } from './readings';

const reading = (growthStepMs: number, longestSetMs: number, heapMb = 100, spilledTables = 1): Reading => ({ growthStepMs, longestSetMs, heapMb, spilledTables });

describe('the readings of the children of the hostile growth test', () => {
  it('median: the middle of the sorted values, whatever the order, without changing the input', () => {
    const values = [9, 1, 5];
    expect(median(values)).toBe(5);
    expect(values).toEqual([9, 1, 5]);
    expect(median([7])).toBe(7);
    expect(median([4, 1, 3, 2, 5])).toBe(3);
  });

  it('a stall or a collector pause in one child moves neither the median step nor the minimum of the longest set', () => {
    const calm = combine([reading(3, 70), reading(3.2, 80), reading(2.8, 75)]);
    const stalled = combine([reading(3, 70), reading(140, 150), reading(2.8, 75)]);
    expect(stalled.growthStepMs).toBeLessThan(10);
    expect(stalled.longestSetMs).toBe(70);
    expect(stalled.longestSetMs).toBe(calm.longestSetMs);
  });

  it('a step that is in every child stays in both readings', () => {
    const combined = combine([reading(18, 150), reading(17, 160), reading(19, 155)]);
    expect(combined.growthStepMs).toBe(18);
    expect(combined.longestSetMs).toBe(150);
  });

  it('the heap is the worst child’s and the spilled tables the fewest', () => {
    const combined = combine([reading(1, 1, 100, 3), reading(1, 1, 300, 0), reading(1, 1, 200, 2)]);
    expect(combined.heapMb).toBe(300);
    expect(combined.spilledTables).toBe(0);
  });
});
