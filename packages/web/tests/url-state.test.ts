import { describe, expect, it } from 'vitest';
import { buildAppUrl, encodeReadablePath, parseAppUrl } from '@/lib/urlState';

describe('urlState deep-link codec', () => {
  it('keeps path slashes readable while safely encoding special characters', () => {
    const raw = '/SJ AI Studio (SH) - 文档/20 Projects/Q&A #1/SMEC CV template.dotx';
    const encoded = encodeReadablePath(raw);
    expect(encoded).toContain('/20%20Projects/Q%26A%20%231/');
    expect(encoded.startsWith('/')).toBe(true);

    const url = buildAppUrl({ view: 'finder', finderPath: raw });
    expect(url).toBe(`/finder?path=${encoded}`);

    const parsed = parseAppUrl(new URL(url, 'http://127.0.0.1:8765'));
    expect(parsed.view).toBe('finder');
    expect(parsed.path).toBe(raw);
    expect(parsed.diff).toBe('');
  });

  it('round-trips LiveUpdates diff deep links with filters and preview tab', () => {
    const diffPath = '/AI Hub - 文档/Global AI Studio/02_Team_Memory/ONTOLOGY.md';
    const url = buildAppUrl({
      view: 'updates',
      diffId: 42,
      diffPath,
      diffTab: 'preview',
      updatesFilters: {
        watchedOnly: true,
        tag: '核心项目',
        modifiedBy: 'Yong Zheng LAI',
        action: '内容变更',
      },
    });
    expect(url).toContain('/updates?');
    expect(url).toContain('watched=1');
    expect(url).toContain('tab=preview');
    expect(url).toContain('diff=/AI%20Hub');

    const parsed = parseAppUrl(new URL(url, 'http://127.0.0.1:8765'));
    expect(parsed).toMatchObject({
      view: 'updates',
      diff: diffPath,
      diffTab: 'preview',
      updatesFilters: {
        watchedOnly: true,
        tag: '核心项目',
        modifiedBy: 'Yong Zheng LAI',
        action: '内容变更',
      },
    });
  });

  it('uses compact diff=1 when diffing the currently selected Finder file', () => {
    const p = '/SJ AI Studio (SH) - 文档/20 Projects/PursuitAI/README.md';
    const url = buildAppUrl({
      view: 'finder',
      finderPath: p,
      diffId: 9,
      diffPath: p,
      diffTab: 'diff',
    });
    expect(url).toContain('path=/SJ%20AI%20Studio');
    expect(url).toContain('&diff=1');
    expect(url.match(/PursuitAI/g)).toHaveLength(1);

    const parsed = parseAppUrl(new URL(url, 'http://127.0.0.1:8765'));
    expect(parsed.view).toBe('finder');
    expect(parsed.path).toBe(p);
    expect(parsed.diff).toBe(p);
  });

  it('supports Teams meeting deep links and root ?path= shorthand', () => {
    const teamUrl = buildAppUrl({ view: 'teams', meetingId: '01KTT3QQ' });
    expect(teamUrl).toBe('/teams?meeting=01KTT3QQ');
    expect(parseAppUrl(new URL(teamUrl, 'http://127.0.0.1:8765'))).toMatchObject({
      view: 'teams',
      meetingId: '01KTT3QQ',
    });

    const shorthand = parseAppUrl(new URL('/?path=/A/B/file.docx', 'http://127.0.0.1:8765'));
    expect(shorthand.view).toBe('finder');
    expect(shorthand.path).toBe('/A/B/file.docx');

    const tagDriveUrl = buildAppUrl({ view: 'finder', finderTag: '核心项目', finderPath: '/A/B' });
    expect(tagDriveUrl).toContain('/finder?tag=');
    expect(tagDriveUrl).toContain('&path=/A/B');
    const parsedTag = parseAppUrl(new URL(tagDriveUrl, 'http://127.0.0.1:8765'));
    expect(parsedTag.view).toBe('finder');
    expect(parsedTag.finderTag).toBe('核心项目');
    expect(parsedTag.path).toBe('/A/B');

    const autoUrl = buildAppUrl({ view: 'settings', settingsSection: 'automation' });
    expect(autoUrl).toBe('/settings/automation');
    const parsedAuto = parseAppUrl(new URL(autoUrl, 'http://127.0.0.1:8765'));
    expect(parsedAuto.view).toBe('settings');
    expect(parsedAuto.settingsSection).toBe('automation');
  });
});
