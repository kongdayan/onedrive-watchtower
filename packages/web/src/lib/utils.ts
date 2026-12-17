import { clsx, type ClassValue } from 'clsx';
import { twMerge } from 'tailwind-merge';

export function cn(...inputs: ClassValue[]): string {
  return twMerge(clsx(inputs));
}

export function formatBytes(bytes: number): string {
  if (!bytes || bytes <= 0) return '0 B';
  const units = ['B', 'KB', 'MB', 'GB', 'TB'];
  let v = bytes;
  let i = 0;
  while (v >= 1024 && i < units.length - 1) {
    v /= 1024;
    i += 1;
  }
  return i === 0
    ? `${Math.round(v)} B`
    : `${v.toFixed(v >= 100 ? 0 : v >= 10 ? 1 : 2)} ${units[i]}`;
}

export function formatTimestamp(ts?: number | null): string {
  if (!ts || ts <= 0) return '—';
  const d = new Date(ts * 1000);
  const pad = (n: number) => String(n).padStart(2, '0');
  return `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())} ${pad(d.getHours())}:${pad(d.getMinutes())}`;
}

export function formatTimeShort(ts?: number | null): string {
  if (!ts || ts <= 0) return '刚刚';
  const d = new Date(ts * 1000);
  const pad = (n: number) => String(n).padStart(2, '0');
  return `${pad(d.getMonth() + 1)}-${pad(d.getDate())} ${pad(d.getHours())}:${pad(d.getMinutes())}:${pad(d.getSeconds())}`;
}

export function formatCount(n?: number | null): string {
  if (n == null) return '0';
  return Number(n).toLocaleString('zh-CN');
}

export function canDiff(
  file: { is_folder: boolean | number; ext: string; size: number },
  max = 20,
) {
  return (
    !file.is_folder &&
    file.size < Math.min(max, 20) * 1024 ** 2 &&
    /^\.?(md|txt|ya?ml|json|csv|tsx?|js|py|html|xml|docx|xlsx|pptx|pdf)$/i.test(file.ext)
  );
}
export function splitList(value: string) {
  return [
    ...new Set(
      value
        .split(/[,，]/)
        .map((s) => s.trim())
        .filter(Boolean),
    ),
  ];
}
