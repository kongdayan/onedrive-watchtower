import { describe, expect, it } from 'vitest';
import { placeholderHealth } from '../src/index.js';

describe('server scaffold', () => {
  it('returns uptime', () => {
    expect(placeholderHealth().uptime_sec).toBeGreaterThanOrEqual(0);
  });
});
