import type { PerfMetrics } from '@watchtower/shared';

export function placeholderHealth(): Pick<PerfMetrics, 'uptime_sec'> {
  return { uptime_sec: Math.floor(process.uptime()) };
}

console.log('Watchtower server scaffold ready:', placeholderHealth());
