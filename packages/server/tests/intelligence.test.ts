import { promises as fs } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { DatabaseSync } from 'node:sqlite';
import { deflateSync } from 'node:zlib';
import JSZip from 'jszip';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import type { AppSettings, PerfMetrics } from '@watchtower/shared';
import { computeTagPulse, computeTeamFocusMatrix } from '../src/services/analytics.js';
import {
  analyzeDocumentDiff,
  analyzeSharePointVersionDiff,
  computeSplitDiffRows,
  computeUnifiedDiff,
  extractDocumentContent,
  extractTextFromBuffer,
  generateStructuredSummary,
  getCachedDiffResult,
  isDiffSupported,
  previewDocument,
  testLlmConnection,
  evictFileToCloud,
} from '../src/services/diff-engine.js';
import { computeSheetDiffs } from '../src/services/sheet-diff.js';
import {
  buildAuthHeaders,
  extractSharePointGuid,
  listSharePointVersions,
  testSharePointConnection,
  validateSharePointSiteUrl,
} from '../src/services/sharepoint.js';
import { generateTagDigest, sendDigestWebhook } from '../src/services/digest.js';

const settings: AppSettings = {
  driveSources: [],
  defaultSilentDays: 7,
  hotspotMinEdits: 2,
  hotspotWindowHours: 48,
  maxDiffFileSizeMb: 2,
  autoEvictAfterDiff: true,
  llm: { enabled: false, baseUrl: '', apiKey: '', model: '' },
  webhook: { enabled: false, provider: 'generic', url: '' },
};
const perf: PerfMetrics = {
  uptime_sec: 123,
  rss_mb: 10,
  heap_used_mb: 1,
  total_requests: 2,
  query_p50_ms: 3,
  query_p95_ms: 5,
  avg_query_ms: 3,
  last_snapshot_ms: null,
  indexed_nodes: 20,
  sse_clients: 0,
};
const day = 86400;
const now = new Date(2026, 11, 17, 12).getTime() / 1000;
let state: DatabaseSync;
let meta: DatabaseSync;
let directory: string | undefined;
const platform = process.platform;

beforeEach(() => {
  vi.useFakeTimers({ toFake: ['Date'] });
  vi.setSystemTime(now * 1000);
  state = new DatabaseSync(':memory:');
  meta = new DatabaseSync(':memory:');
  state.exec(`
    CREATE TABLE watchlist(id INTEGER PRIMARY KEY,item_id INTEGER,name TEXT,path TEXT,is_folder INTEGER,
      tags_json TEXT,description TEXT,include_subfolders INTEGER,created_at INTEGER,silent_days INTEGER);
    CREATE TABLE update_events(id INTEGER PRIMARY KEY,item_id INTEGER,scope_key TEXT DEFAULT '',name TEXT,path TEXT,old_path TEXT,
      is_folder INTEGER DEFAULT 0,ext TEXT DEFAULT 'md',size INTEGER DEFAULT 42,materialized INTEGER DEFAULT 0,
      modified_by TEXT,actions_json TEXT,synced_at INTEGER,mtime INTEGER,received_at INTEGER);
    CREATE TABLE doc_snapshots(item_id INTEGER PRIMARY KEY,path TEXT,content_hash TEXT,
      text_content TEXT,updated_at INTEGER,modified_by TEXT);
    CREATE TABLE doc_diff_cache(item_id INTEGER PRIMARY KEY,result_json TEXT,analyzed_at INTEGER);
  `);
  meta.exec(`CREATE TABLE items(id INTEGER PRIMARY KEY,parent_id INTEGER,name TEXT,is_folder INTEGER,
    last_change INTEGER,last_action TEXT,size INTEGER DEFAULT 10,materialized INTEGER DEFAULT 1,modified_by TEXT)`);
});
afterEach(async () => {
  Object.defineProperty(process, 'platform', { value: platform });
  vi.useRealTimers();
  vi.restoreAllMocks();
  vi.unstubAllGlobals();
  state.close();
  meta.close();
  if (directory) await fs.rm(directory, { recursive: true, force: true });
  directory = undefined;
});

function watch(id: number, path: string, tags: string[], folder = true, threshold = 7) {
  state
    .prepare("INSERT INTO watchlist VALUES(?,?,?,?,?,?,'负责人跟进',1,?,?)")
    .run(
      id,
      id,
      path.split('/').at(-1) ?? '',
      path,
      Number(folder),
      JSON.stringify(tags),
      now - 30 * day,
      threshold,
    );
}
function item(
  id: number,
  parent: number,
  name: string,
  age: number,
  member = '',
  folder = false,
  action = '修改',
) {
  meta
    .prepare(
      'INSERT INTO items(id,parent_id,name,is_folder,last_change,last_action,modified_by) VALUES (?,?,?,?,?,?,?)',
    )
    .run(id, parent, name, Number(folder), now - age, action, member);
}
function event(
  id: number,
  path: string,
  age: number,
  member: string,
  oldPath = '',
  action = '编辑',
) {
  state
    .prepare(
      'INSERT INTO update_events(item_id,name,path,old_path,modified_by,actions_json,synced_at) VALUES(?,?,?,?,?,?,?)',
    )
    .run(
      id,
      path.split('/').at(-1) ?? '',
      path,
      oldPath,
      member,
      JSON.stringify([action]),
      now - age,
    );
}
function fixture() {
  watch(1, '/Launch', ['产品', '核心项目']);
  watch(2, '/Launch/Design', ['产品']);
  watch(5, '/Archive', ['资料'], true, 5);
  watch(6, '/priority.md', ['高优跟踪'], false);
  watch(7, '/old.md', ['资料'], false);
  item(1, 0, 'Launch', 30 * day, '', true);
  item(2, 1, 'Design', 15 * day, '', true);
  item(3, 2, 'plan.md', 60, 'Ada');
  item(4, 2, 'spec.md', day, 'Bo', false, '新建');
  item(5, 0, 'Archive', 25 * day, '', true);
  item(8, 5, 'archived.md', 6 * day, 'Bo');
  item(6, 0, 'priority.md', 8 * day, 'Chen');
  item(7, 0, 'old.md', 14 * day, 'Chen');
  event(3, '/Launch/Design/plan.md', 60, 'Ada');
  event(3, '/Launch/Design/plan.md', day, 'Ada');
  event(9, '/Else/moved.md', 300, 'Bo', '/Launch/Design/moved.md', '移动');
  for (const age of [120, 240, 360]) event(10, '/Launchpad/unwatched.md', age, 'Chris');
  event(11, '/Else/expired.md', 49 * 3600, 'Chris');
  event(11, '/Else/expired.md', day, 'Chris');
}
const pulse = () => computeTagPulse(state, meta, { settings, perf });
describe('Tag Pulse and Team Focus', () => {
  it('merges live edits, old paths and indexed descendants without duplicating files or tags', () => {
    fixture();
    const result = pulse();
    expect(result.perf).toEqual(perf);
    expect(result.summary).toEqual({
      total_tags: 4,
      total_watched_items: 5,
      today_changes: 2,
      window_changes: 5,
      hotspot_count: 1,
      silent_alert_count: 3,
      active_member_count: 2,
    });
    expect(result.tags.find((t) => t.tag === '产品')).toMatchObject({
      watch_count: 2,
      window_changes: 4,
      window_creates: 1,
      window_edits: 2,
      today_changes: 2,
      latest_change_at: now - 60,
      is_silent: false,
      hotspot_count: 1,
      active_members: ['Ada', 'Bo'],
    });
    expect(result.tags.find((t) => t.tag === '核心项目')?.recent_files.map((f) => f.path)).toEqual([
      '/Launch/Design/plan.md',
      '/Else/moved.md',
      '/Launch/Design/spec.md',
    ]);
    // Default hotspotScope='watched' excludes unwatched drive noise (item 10)
    expect(result.hotspots.map((h) => [h.item_id, h.edit_count, h.modifiers])).toEqual([
      [3, 2, ['Ada']],
    ]);
    // Explicit hotspotScope='all' surfaces whole-drive hotspots too
    const allHot = computeTagPulse(state, meta, { settings, perf, hotspotScope: 'all' });
    expect(allHot.hotspots.map((h) => [h.item_id, h.edit_count, h.modifiers])).toEqual([
      [3, 2, ['Ada']],
      [10, 3, ['Chris']],
    ]);
    expect(result.tags.find((t) => t.tag === '资料')?.is_silent).toBe(true);
    expect(
      result.silent_alerts.map((a) => [a.item_id, a.days_since_last_change, a.severity]),
    ).toEqual([
      [7, 14, 'critical'],
      [6, 8, 'warning'],
      [5, 6, 'warning'],
    ]);
  });

  it('disables silent alerts when silent_days is 0 and groups untagged watches under 未分类', () => {
    watch(1, '/Reference', [], true, 0);
    item(1, 0, 'Reference', 30 * day, '', true);
    item(2, 1, 'guide.md', 60, 'Ada');
    event(2, '/Reference/guide.md', 60, 'Ada');
    const res = pulse();
    expect(res.silent_alerts).toEqual([]);
    expect(res.tags).toHaveLength(1);
    expect(res.tags[0]).toMatchObject({
      tag: '未分类',
      watch_count: 1,
      window_changes: 1,
      is_silent: false,
    });
    const matrix = computeTeamFocusMatrix(state, meta, { windowDays: 7 });
    expect(matrix.tags).toEqual(['未分类']);
    expect(matrix.cells[0]).toMatchObject({ member: 'Ada', tag: '未分类', change_count: 1 });
  });

  it('checks history beyond the window and supports legacy thresholds, direct watches and disabled recursion', () => {
    watch(1, '/A', ['A']);
    watch(2, '/B', ['B']);
    state.exec(
      'ALTER TABLE watchlist DROP COLUMN silent_days; UPDATE watchlist SET include_subfolders=0 WHERE id=2',
    );
    item(1, 0, 'A', 100 * day, '', true);
    item(3, 1, 'old.md', 12 * day, 'M');
    item(2, 0, 'B', 13 * day, '', true);
    item(4, 2, 'skip.md', 1, 'M');
    event(3, '/A/old.md', 9 * day, 'M');
    event(4, '/B/skip.md', 60, 'M');
    const result = computeTagPulse(state, meta, {
      settings: { ...settings, defaultSilentDays: 10 },
      perf,
    });
    expect(result.summary.window_changes).toBe(0);
    expect(result.silent_alerts).toMatchObject([
      { watch_id: 2, silent_days_threshold: 10, days_since_last_change: 13 },
    ]);
    expect(result.tags[0]?.tag).toBe('B');
    expect(result.tags[1]?.latest_change_at).toBe(now - 9 * day);
  });

  it('isolates equal paths across drive scopes and honors configurable hotspot windows', () => {
    watch(1, '/A', ['A']);
    state.exec("ALTER TABLE watchlist ADD COLUMN scope_key TEXT DEFAULT 'one'");
    for (const age of [1, 2, 3, 3700]) event(2, '/A/report.md', age, 'Bob', '', '内容变更');
    state.exec("UPDATE update_events SET scope_key='two'");
    const result = computeTagPulse(state, meta, {
      settings: { ...settings, hotspotWindowHours: 1, hotspotMinEdits: 3 },
      perf,
      hotspotScope: 'all',
    });
    expect(result.summary.window_changes).toBe(0);
    expect(result.hotspots).toMatchObject([{ edit_count: 3, tags: [] }]);
  });

  it('counts member activity once across labels and drills down to unique files', () => {
    fixture();
    const result = computeTeamFocusMatrix(state, meta, { windowDays: 7 });
    expect(result.members).toEqual([
      { name: 'Bo', total_changes: 3, tag_count: 3 },
      { name: 'Ada', total_changes: 2, tag_count: 2 },
    ]);
    expect(result.cells.find((c) => c.member === 'Ada' && c.tag === '产品')).toMatchObject({
      change_count: 2,
      file_count: 1,
      latest_at: now - 60,
      top_files: [{ item_id: 3, name: 'plan.md' }],
    });
    expect(
      result.cells
        .find((c) => c.member === 'Bo' && c.tag === '核心项目')
        ?.top_files.map((f) => f.item_id),
    ).toEqual([9, 4]);
    expect(
      computeTeamFocusMatrix(state, meta, { windowDays: 30 }).members.map((m) => m.name),
    ).toContain('Chen');
    for (let i = 0; i < 20; i++) item(100 + i, 1, `file${i}`, i, 'Dee');
    const cell = computeTeamFocusMatrix(state, meta, { windowDays: 90 }).cells.find(
      (c) => c.member === 'Dee',
    );
    expect(cell?.file_count).toBe(20);
    expect(cell?.top_files).toHaveLength(15);
    expect(pulse().tags[0]?.recent_files).toHaveLength(6);
  });

  it('keeps global hotspots with no watches and excludes anonymous matrix activity', () => {
    event(3, '/x', 1, 'M');
    event(3, '/x', 2, 'M');
    expect(pulse().hotspots).toHaveLength(1);
    expect(computeTeamFocusMatrix(state, meta, {})).toEqual({
      window_days: 7,
      tags: [],
      members: [],
      cells: [],
    });
    watch(5, '/y', ['Quiet'], false);
    event(5, '/renamed', 1, '  ');
    expect(computeTeamFocusMatrix(state, meta, {})).toMatchObject({
      tags: ['Quiet'],
      members: [],
      cells: [],
    });
    expect(pulse().summary.window_changes).toBe(1);
  });
});

async function docx(body: string) {
  const zip = new JSZip();
  zip.file(
    'word/document.xml',
    `<w:document><w:p><w:r><w:t># A &amp; </w:t></w:r><w:r><w:t>B</w:t></w:r></w:p>
    <w:p><w:r><w:t>${body}</w:t></w:r></w:p></w:document>`,
  );
  return zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
}

async function document(buffer: Buffer, ext = 'docx') {
  directory = await fs.mkdtemp(join(tmpdir(), 'watchtower-intel-'));
  const name = 'plan.' + ext;
  const localFilePath = join(directory, name);
  await fs.writeFile(localFilePath, buffer);
  const item = {
    id: 3,
    name,
    path: '/Launch/Design/' + name,
    ext,
    size: buffer.length,
    modified_by: 'Ada',
    content_hash: 'v1',
  };
  return {
    stateDb: state,
    item,
    localFilePath,
    settings,
    evictFn: vi.fn(async () => ({ evicted: true, note: 'done' })),
  };
}

describe('document analysis', () => {
  it('extracts Word runs, caches a baseline, and compares the next version', async () => {
    const buffer = await docx('原定 12 月');
    expect(await extractTextFromBuffer('.DOCX', buffer)).toBe('# A & B\n原定 12 月');
    const params = await document(buffer);
    expect(getCachedDiffResult(state, 3)).toBeNull();
    const first = await analyzeDocumentDiff(params);
    expect(first.has_previous_snapshot).toBe(false);
    expect(getCachedDiffResult(state, 3)).toEqual(first);
    const next = await docx('- 风险：预算审批延期至 2027-01-20 @Bo');
    await fs.writeFile(params.localFilePath, next);
    const second = await analyzeDocumentDiff({
      ...params,
      item: { ...params.item, size: next.length, content_hash: 'v2' },
    });
    expect(second).toMatchObject({
      has_previous_snapshot: true,
      added_lines: 1,
      removed_lines: 1,
      was_cloud_only: false,
      evicted_after_read: false,
    });
    expect(second.diff_lines).toEqual([
      { type: 'context', text: '# A & B' },
      { type: 'removed', text: '原定 12 月' },
      { type: 'added', text: '- 风险：预算审批延期至 2027-01-20 @Bo' },
    ]);
    expect(second.summary).toMatchObject({
      mode: 'heuristic',
      core_change: expect.stringContaining('新增 1 行'),
      decisions_and_risks: expect.stringContaining('2027-01-20'),
      impact_and_people: expect.stringMatching(/Ada.*@Bo/),
    });
    expect(getCachedDiffResult(state, 3)).toEqual(second);
    expect(state.prepare('SELECT content_hash FROM doc_snapshots').get()?.content_hash).toBe('v2');
    expect(params.evictFn).not.toHaveBeenCalled();
  });

  it('only evicts previously dataless files on macOS when enabled, even if extraction fails', async () => {
    const params = await document(Buffer.from('text'), 'txt');
    const stat = await fs.stat(params.localFilePath);
    const fake = vi.spyOn(fs, 'stat').mockResolvedValue(Object.assign(stat, { blocks: 0 }));
    Object.defineProperty(process, 'platform', { value: 'linux' });
    expect((await analyzeDocumentDiff(params)).was_cloud_only).toBe(false);
    expect((await evictFileToCloud(params.localFilePath)).evicted).toBe(false);
    Object.defineProperty(process, 'platform', { value: 'darwin' });
    const off = await analyzeDocumentDiff({
      ...params,
      settings: { ...settings, autoEvictAfterDiff: false },
    });
    expect(off.was_cloud_only).toBe(true);
    expect(params.evictFn).not.toHaveBeenCalled();
    const read = vi.spyOn(fs, 'readFile');
    fake.mockClear();
    const result = await analyzeDocumentDiff(params);
    expect(fake.mock.invocationCallOrder[0]).toBeLessThan(read.mock.invocationCallOrder[0]!);
    expect(result).toMatchObject({
      was_cloud_only: true,
      evicted_after_read: true,
      evict_note: 'done',
    });
    expect(params.evictFn).toHaveBeenCalledExactlyOnceWith(params.localFilePath);
    await expect(
      analyzeDocumentDiff({ ...params, item: { ...params.item, ext: 'docx' } }),
    ).rejects.toThrow();
    expect(params.evictFn).toHaveBeenCalledTimes(2);
  });

  it('validates format and actual size, and rolls back snapshot updates on cache failure', async () => {
    expect(isDiffSupported('bin', 1, 1).supported).toBe(false);
    expect(isDiffSupported('tsx', 1024 ** 2, 1).supported).toBe(true);
    expect(isDiffSupported('txt', 1024 ** 2 + 1, 1).supported).toBe(false);
    const params = await document(Buffer.from('old'), 'txt');
    await expect(analyzeDocumentDiff({ ...params, localFilePath: null })).rejects.toThrow();
    await analyzeDocumentDiff(params);
    await fs.writeFile(params.localFilePath, 'updated');
    await expect(
      analyzeDocumentDiff({
        ...params,
        settings: { ...settings, maxDiffFileSizeMb: 4 / 1024 ** 2 },
      }),
    ).rejects.toThrow(/MB/);
    state.exec(
      "CREATE TRIGGER fail BEFORE UPDATE ON doc_diff_cache BEGIN SELECT RAISE(ABORT,'cache error'); END",
    );
    await expect(analyzeDocumentDiff(params)).rejects.toThrow('cache error');
    expect(state.prepare('SELECT text_content FROM doc_snapshots').get()?.text_content).toBe('old');
  });

  it('orders slide and worksheet numbers and decodes rich strings, sparse and inline cells', async () => {
    const zip = new JSZip();
    for (const n of [10, 2]) {
      zip.file(`ppt/slides/slide${n}.xml`, `<a:t>Slide &lt;${n}&gt;</a:t>`);
      zip.file(
        `xl/worksheets/sheet${n}.xml`,
        `<row><c r="A1" t="s"><v>0</v></c><c r="C1"><v>${n}</v></c>
        <c r="D1" t="inlineStr"><is><t>OK</t></is></c></row>`,
      );
    }
    zip.file('xl/sharedStrings.xml', '<sst><si><r><t>QA</t></r><r><t>&#33;</t></r></si></sst>');
    const buffer = await zip.generateAsync({ type: 'nodebuffer' });
    expect(await extractTextFromBuffer('pptx', buffer)).toBe(
      '--- Slide 2 ---\nSlide <2>\n--- Slide 10 ---\nSlide <10>',
    );
    expect(await extractTextFromBuffer('xlsx', buffer)).toBe(
      '--- Sheet 2 ---\nQA!\t\t2\tOK\n--- Sheet 10 ---\nQA!\t\t10\tOK',
    );
  });

  it('extracts plain, compressed and UTF-16 PDF strings and tolerates malformed streams', async () => {
    const pdf = Buffer.concat([
      Buffer.from(
        '%PDF\n<< >>\nstream\nBT (A\\(B\\)) Tj ET\nendstream\n<< /Filter /FlateDecode >>\nstream\n',
      ),
      deflateSync(Buffer.from('BT [(De) 40 (lay)] TJ <FEFF98CE9669> Tj ET')),
      Buffer.from('\nendstream\n<< /Filter /FlateDecode >>\nstream\ncorrupt\nendstream'),
    ]);
    expect(await extractTextFromBuffer('pdf', pdf)).toBe('A(B)\nDelay\n风险');
    expect(await extractTextFromBuffer('pdf', Buffer.from('\ufeff测试报告', 'utf16le'))).toBe(
      '测试报告',
    );
    expect(await extractTextFromBuffer('pdf', Buffer.from('readable fallback'))).toContain(
      'readable fallback',
    );
    expect(await extractTextFromBuffer('md', Buffer.from('x'.repeat(200001)))).toHaveLength(200000);
  });

  it('keeps three lines on either side of changes and caps output without truncating counts', () => {
    expect(computeUnifiedDiff('a', 'a')).toMatchObject({
      added_lines: 0,
      removed_lines: 0,
      diff_lines: [],
    });
    expect(computeUnifiedDiff('a', 'a\nb')).toMatchObject({ added_lines: 1, removed_lines: 0 });
    const text = Array.from({ length: 50 }, (_, i) => 'line ' + i).join('\n');
    const diff = computeUnifiedDiff(text, text.replace('line 10', 'x').replace('line 40', 'y'));
    expect(
      diff.diff_lines.filter((l) => l.type === 'context' && l.text.startsWith('line')),
    ).toHaveLength(12);
    const large = computeUnifiedDiff('', 'a\n'.repeat(500));
    expect(large.added_lines).toBe(500);
    expect(large.diff_lines).toHaveLength(300);
  });

  it('accepts only complete LLM JSON and falls back on API, parse or network errors', async () => {
    const llmConfig = {
      enabled: true,
      model: 'test',
      baseUrl: 'https://example.invalid/v1/',
      apiKey: 'test',
    };
    const input = {
      name: 'a.md',
      path: '/a.md',
      modifiedBy: 'M',
      oldText: '',
      newText: 'risk',
      diffLines: [{ type: 'added' as const, text: 'risk' }],
      addedLines: 1,
      removedLines: 0,
      llmConfig,
    };
    const summary = { core_change: '更新', decisions_and_risks: '延期', impact_and_people: '研发' };
    const mock = vi
      .fn()
      .mockResolvedValueOnce(
        Response.json({ choices: [{ message: { content: JSON.stringify(summary) } }] }),
      )
      .mockResolvedValueOnce(Response.json({ choices: [{ message: { content: '{}' } }] }))
      .mockResolvedValueOnce(new Response('', { status: 503 }))
      .mockRejectedValueOnce(new Error('timeout'));
    vi.stubGlobal('fetch', mock);
    expect(await generateStructuredSummary(input)).toEqual({
      ...summary,
      mode: 'llm',
      model: 'test',
    });
    expect(mock).toHaveBeenCalledWith(
      'https://example.invalid/v1/chat/completions',
      expect.objectContaining({ method: 'POST', signal: expect.any(AbortSignal) }),
    );
    for (let i = 0; i < 3; i++)
      expect((await generateStructuredSummary(input)).mode).toBe('heuristic');
  });
});

describe('digest and delivery', () => {
  it('uses cached excerpts, deduplicates cross-tag totals and honors filters', async () => {
    fixture();
    const params = await document(Buffer.from('# 发布计划'), 'md');
    await analyzeDocumentDiff(params);
    const digest = generateTagDigest(state, meta, { window_days: 7 }, settings);
    expect(digest.stats).toEqual({
      tags_covered: 4,
      total_changes: 5,
      contributors: 2,
      silent_alerts: 3,
    });
    for (const s of [
      '## 产品',
      '## 核心项目',
      'plan.md',
      '发布计划',
      '48 小时热点',
      '静默预警',
      'priority.md',
      '团队贡献',
      'Ada',
    ])
      expect(digest.markdown).toContain(s);
    const filtered = generateTagDigest(
      state,
      meta,
      { window_days: 7, tags: ['产品'], include_diffs: false, include_silent: false },
      settings,
    );
    expect(filtered.stats).toMatchObject({ tags_covered: 1, total_changes: 4, silent_alerts: 0 });
    expect(filtered.markdown).not.toMatch(/静默|核心项目|发布计划|priority.md/);
  });

  it('validates URLs, formats all providers and reports delivery failures without throwing', async () => {
    const mock = vi
      .fn()
      .mockResolvedValueOnce(Response.json({ code: 0 }))
      .mockResolvedValueOnce(new Response('1'))
      .mockResolvedValueOnce(new Response(null, { status: 204 }))
      .mockResolvedValueOnce(Response.json({ code: 400 }))
      .mockResolvedValueOnce(new Response('', { status: 403 }))
      .mockRejectedValueOnce(new Error('offline'));
    vi.stubGlobal('fetch', mock);
    const send = (provider: 'feishu' | 'teams' | 'generic', url = 'https://example.invalid/hook') =>
      sendDigestWebhook({ enabled: true, provider, url }, 'Title', 'Body');
    expect((await send('teams', 'file:///tmp')).ok).toBe(false);
    expect((await send('generic', 'bad')).ok).toBe(false);
    expect((await sendDigestWebhook(settings.webhook, 'T', 'B')).ok).toBe(false);
    expect(mock).not.toHaveBeenCalled();
    for (const provider of ['feishu', 'teams', 'generic'] as const)
      expect((await send(provider)).ok).toBe(true);
    const bodies = mock.mock.calls.map(([, opts]) => JSON.parse(opts.body));
    expect(bodies[0]).toMatchObject({
      msg_type: 'interactive',
      card: { elements: [{ content: 'Body' }] },
    });
    expect(bodies[1].attachments[0].content.type).toBe('AdaptiveCard');
    expect(bodies[2]).toMatchObject({
      title: 'Title',
      markdown: 'Body',
      sent_at: expect.any(String),
    });
    expect((await send('feishu')).ok).toBe(false);
    expect(await send('teams')).toMatchObject({ ok: false, status: 403 });
    expect((await send('generic')).ok).toBe(false);
  });

  it('extracts named Excel sheets and aligns split diff rows with accurate line numbers', async () => {
    const zip = new JSZip();
    zip.file(
      'xl/workbook.xml',
      '<?xml version="1.0"?><workbook xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Q1预算" sheetId="1" r:id="rId1"/></sheets></workbook>',
    );
    zip.file(
      'xl/_rels/workbook.xml.rels',
      '<?xml version="1.0"?><Relationships><Relationship Id="rId1" Target="worksheets/sheet1.xml"/></Relationships>',
    );
    zip.file(
      'xl/sharedStrings.xml',
      '<?xml version="1.0"?><sst><si><t>项目</t></si><si><t>预算</t></si><si><t>Watchtower</t></si></sst>',
    );
    zip.file(
      'xl/worksheets/sheet1.xml',
      '<?xml version="1.0"?><worksheet><sheetData><row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>1</v></c></row><row r="2"><c r="A2" t="s"><v>2</v></c><c r="B2"><v>120000</v></c></row></sheetData></worksheet>',
    );
    const buf = await zip.generateAsync({ type: 'nodebuffer' });
    const extracted = await extractDocumentContent('xlsx', buf);
    expect(extracted.text).toContain('--- Sheet: Q1预算 ---');
    expect(extracted.sheets?.[0]).toMatchObject({
      name: 'Q1预算',
      headers: ['项目', '预算'],
      rows: [['Watchtower', '120000']],
      total_rows: 2,
    });

    const rows = computeSplitDiffRows(
      'line1\nbudget=120000\nline3\n',
      'line1\nbudget=150000\nline3\nline4\n',
    );
    expect(rows.find((r) => r.type === 'modified')).toEqual({
      type: 'modified',
      old_line: 2,
      new_line: 2,
      old_text: 'budget=120000',
      new_text: 'budget=150000',
    });
    expect(rows.find((r) => r.type === 'added')).toMatchObject({
      old_line: null,
      new_line: 4,
      new_text: 'line4',
    });
  });

  it('validates SharePoint hosts, lists cloud versions, and diffs two .docx cloud revisions in memory', async () => {
    expect(extractSharePointGuid('"{3C621682-B6F0-44C8-950C-3B57566DB1E8},300"')).toBe(
      '3c621682-b6f0-44c8-950c-3b57566db1e8',
    );
    expect(extractSharePointGuid('invalid')).toBeNull();
    expect(() => validateSharePointSiteUrl('https://evil.example.com/site')).toThrow();
    expect(() => validateSharePointSiteUrl('http://contoso.sharepoint.com/site')).toThrow();
    expect(
      buildAuthHeaders({ enabled: true, authMode: 'cookie', credential: 'Cookie: FedAuth=abc; rtFa=xyz' }),
    ).toEqual({ Cookie: 'FedAuth=abc; rtFa=xyz' });
    expect(
      buildAuthHeaders({
        enabled: true,
        authMode: 'cookie',
        credential: JSON.stringify([
          { domain: 'contoso.sharepoint.com', name: 'FedAuth', value: 'f1' },
          { domain: '.sharepoint.com', name: 'rtFa', value: 'r2' },
          { domain: 'other.example.com', name: 'ignore', value: 'x' },
        ]),
      }),
    ).toEqual({ Cookie: 'FedAuth=f1; rtFa=r2' });
    expect(
      buildAuthHeaders({ enabled: true, authMode: 'bearer', credential: 'Bearer tok123' }),
    ).toEqual({ Authorization: 'Bearer tok123' });

    const makeDocx = async (lines: string[]) => {
      const zip = new JSZip();
      zip.file(
        'word/document.xml',
        `<w:document><w:body>${lines.map((l) => `<w:p><w:r><w:t>${l}</w:t></w:r></w:p>`).join('')}</w:body></w:document>`,
      );
      return zip.generateAsync({ type: 'nodebuffer' });
    };
    const oldBuf = await makeDocx(['Handover Plan', 'Owner: Rachel', 'Budget: 100k']);
    const newBuf = await makeDocx(['Handover Plan', 'Owner: Cat', 'Budget: 120k', 'Risk: delay 1 week']);

    const spConfig = { enabled: true, authMode: 'cookie' as const, credential: 'FedAuth=1; rtFa=2' };
    const siteUrl = 'https://contoso.sharepoint.com/teams/AIHub';
    const guid = '3c621682-b6f0-44c8-950c-3b57566db1e8';

    const mockFetch = vi.fn(async (url: string) => {
      if (url.includes('/_api/web?$select=Title')) {
        return Response.json({ Title: 'AI Hub', Url: siteUrl });
      }
      if (url.includes('/_api/web/currentuser')) {
        return Response.json({ Title: 'Wen Yan KONG', Email: 'wenyan@example.com' });
      }
      if (url.includes('/Versions?$select=')) {
        return Response.json({
          value: [
            {
              ID: 512,
              VersionLabel: '29.0',
              Created: '2026-12-16T08:00:00Z',
              Size: oldBuf.length,
              CheckInComment: '',
              IsCurrentVersion: false,
              Url: '_vti_history/512/Shared Documents/Handover.docx',
              CreatedBy: { Title: 'Rachel' },
            },
          ],
        });
      }
      if (url.includes(`GetFileById('${guid}')?$select=`)) {
        return Response.json({
          UIVersionLabel: '30.0',
          TimeLastModified: '2026-12-17T09:00:00Z',
          Length: newBuf.length,
          Name: 'Handover.docx',
          ModifiedBy: { Title: 'Cat' },
        });
      }
      if (url.includes('/Versions(512)/$value')) {
        return new Response(oldBuf, { status: 200 });
      }
      if (url.endsWith('/$value')) {
        return new Response(newBuf, { status: 200 });
      }
      return new Response('Not found', { status: 404 });
    });
    vi.stubGlobal('fetch', mockFetch);

    const conn = await testSharePointConnection(siteUrl, spConfig);
    expect(conn).toMatchObject({ ok: true, site_title: 'AI Hub', user_title: 'Wen Yan KONG' });

    const versions = await listSharePointVersions(siteUrl, guid, spConfig);
    expect(versions.map((v) => v.version_label)).toEqual(['30.0', '29.0']);

    const diff = await analyzeSharePointVersionDiff({
      stateDb: state,
      item: {
        id: 99198,
        name: 'Handover.docx',
        path: '/AI Hub/Handover.docx',
        ext: 'docx',
        size: newBuf.length,
        modified_by: 'Cat',
        content_hash: 'h',
      },
      siteUrl,
      guid,
      settings: { ...settings, sharepoint: spConfig },
    });
    expect(diff.source).toBe('sharepoint');
    expect(diff.has_previous_snapshot).toBe(true);
    expect(diff.left_version_label).toBe('v29.0');
    expect(diff.right_version_label).toBe('v30.0');
    expect(diff.old_text).toContain('Owner: Rachel');
    expect(diff.new_text).toContain('Owner: Cat');
    expect(diff.split_rows?.some((r) => r.type === 'modified' && r.old_text === 'Owner: Rachel')).toBe(
      true,
    );
    expect(diff.available_versions).toHaveLength(2);
    expect(getCachedDiffResult(state, 99198)?.source).toBe('sharepoint');

    // SharePoint-unified previewDocument reads directly from RAM without any localFilePath
    const preview = await previewDocument({
      stateDb: state,
      item: {
        id: 99198,
        name: 'Handover.docx',
        path: '/AI Hub/Handover.docx',
        ext: 'docx',
        size: newBuf.length,
        modified_by: 'Cat',
        content_hash: 'h',
      },
      localFilePath: null,
      siteUrl,
      guid,
      settings: { ...settings, sharepoint: spConfig },
    });
    expect(preview.source).toBe('sharepoint');
    expect(preview.content).toContain('Owner: Cat');
    expect(preview.was_cloud_only).toBe(false);

    // LLM connection test validates config and reports latency on success
    const llmMock = vi
      .fn()
      .mockResolvedValueOnce(Response.json({ choices: [{ message: { content: 'OK' } }] }));
    vi.stubGlobal('fetch', llmMock);
    const llmRes = await testLlmConnection({
      enabled: true,
      baseUrl: 'https://example.invalid/v1',
      model: 'gpt-4o-mini',
      apiKey: 'sk-test',
    });
    expect(llmRes.ok).toBe(true);
    expect(llmRes.message).toContain('gpt-4o-mini');
  });

  it('formats Excel date styles and computes cell-level spreadsheet diffs with row alignment', async () => {
    const makeXlsx = async (rowsXml: string) => {
      const zip = new JSZip();
      zip.file(
        'xl/workbook.xml',
        '<?xml version="1.0"?><workbook xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Channel Plan" sheetId="1" r:id="rId1"/></sheets></workbook>',
      );
      zip.file(
        'xl/_rels/workbook.xml.rels',
        '<?xml version="1.0"?><Relationships><Relationship Id="rId1" Target="worksheets/sheet1.xml"/></Relationships>',
      );
      zip.file(
        'xl/styles.xml',
        '<?xml version="1.0"?><styleSheet><cellXfs count="2"><xf numFmtId="0"/><xf numFmtId="14"/></cellXfs></styleSheet>',
      );
      zip.file(
        'xl/worksheets/sheet1.xml',
        `<?xml version="1.0"?><worksheet><sheetData>${rowsXml}</sheetData></worksheet>`,
      );
      return zip.generateAsync({ type: 'nodebuffer' });
    };

    const v1 = await makeXlsx(
      `<row r="1"><c r="A1" t="inlineStr"><is><t>Channel</t></is></c><c r="B1" t="inlineStr"><is><t>Cadence</t></is></c><c r="C1" t="inlineStr"><is><t>Date</t></is></c></row>` +
        `<row r="7"><c r="A7" t="inlineStr"><is><t>Everyday AI</t></is></c><c r="B7" t="inlineStr"><is><t>2-3/week</t></is></c><c r="C7" s="1"><v>46005</v></c></row>`,
    );
    const v2 = await makeXlsx(
      `<row r="1"><c r="A1" t="inlineStr"><is><t>Channel</t></is></c><c r="B1" t="inlineStr"><is><t>Cadence</t></is></c><c r="C1" t="inlineStr"><is><t>Date</t></is></c></row>` +
        `<row r="2"><c r="A2" t="inlineStr"><is><t>Inserted Row</t></is></c><c r="B2" t="inlineStr"><is><t>1/week</t></is></c></row>` +
        `<row r="8"><c r="A8" t="inlineStr"><is><t>Everyday AI</t></is></c><c r="B8" t="inlineStr"><is><t>2/week</t></is></c><c r="C8" s="1"><v>46005</v></c></row>`,
    );

    const e1 = await extractDocumentContent('xlsx', v1);
    const e2 = await extractDocumentContent('xlsx', v2);
    expect(e1.text).toContain('2025-12-14');
    const diffs = computeSheetDiffs(e1.parsedSheets, e2.parsedSheets);
    expect(diffs).toHaveLength(1);
    expect(diffs?.[0]?.name).toBe('Channel Plan');
    expect(diffs?.[0]?.added_rows).toBe(1);
    expect(diffs?.[0]?.modified_rows).toBe(1);
    expect(diffs?.[0]?.cell_changes).toContainEqual(
      expect.objectContaining({
        cell_ref: 'B8',
        col_header: 'Cadence',
        row_label: 'Everyday AI',
        old_value: '2-3/week',
        new_value: '2/week',
      }),
    );
  });
});
