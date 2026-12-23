import { afterEach, describe, expect, it, vi } from 'vitest';
import { settleWithin } from '../../src/main/settle-within';

afterEach(() => {
  vi.useRealTimers();
});

describe('settleWithin', () => {
  it('W1: true when the work finishes before the timeout', async () => {
    vi.useFakeTimers();
    const work = new Promise((resolve) => setTimeout(resolve, 100));
    const result = settleWithin(work, 2000);
    await vi.advanceTimersByTimeAsync(100);
    await expect(result).resolves.toBe(true);
  });

  it('W2: true also when the work fails (quitting must not hang on a failed write)', async () => {
    vi.useFakeTimers();
    const work = new Promise((_resolve, reject) => setTimeout(() => reject(new Error('EBUSY')), 50));
    const result = settleWithin(work, 2000);
    await vi.advanceTimersByTimeAsync(50);
    await expect(result).resolves.toBe(true);
  });

  it('W3: false when the timeout comes first', async () => {
    vi.useFakeTimers();
    const work = new Promise(() => {});
    const result = settleWithin(work, 2000);
    await vi.advanceTimersByTimeAsync(1999);
    let settled = false;
    void result.then(() => {
      settled = true;
    });
    await Promise.resolve();
    expect(settled).toBe(false);
    await vi.advanceTimersByTimeAsync(1);
    await expect(result).resolves.toBe(false);
  });

  it('W4: an already finished work gives true at once', async () => {
    await expect(settleWithin(Promise.resolve(), 0)).resolves.toBe(true);
  });
});
