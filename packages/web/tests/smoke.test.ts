import { describe, expect, it } from 'vitest';
import { formatBytes } from '../src/lib/utils';

describe('web utils', () => {
  it('formats bytes cleanly', () => {
    expect(formatBytes(0)).toBe('0 B');
    expect(formatBytes(1024)).toBe('1.00 KB');
  });
});
