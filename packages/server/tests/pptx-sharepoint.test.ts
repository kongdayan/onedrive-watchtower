import { mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import path from 'node:path';
import JSZip from 'jszip';
import { afterEach, describe, expect, it, vi } from 'vitest';
import type { AppSettings, SharePointAuthStatus } from '@watchtower/shared';
import { ensureMetaSchema, initStateDb, openStateDb, withMetaDb, withStateDb } from '../src/db/database.js';
import { analyzeDocumentDiff } from '../src/services/diff-engine.js';
import {
  diffPptxStructures,
  extractDrawingParagraphs,
  extractPptxDeep,
} from '../src/services/pptx-diff.js';
import { loadSettings, saveSettings } from '../src/services/settings.js';
import {
  inspectSharePointCredentialExpiry,
  mergeRenewedSetCookies,
  setSharePointAuthObserver,
} from '../src/services/sharepoint.js';
import {
  computeSharePointAuthStatus,
  SharePointAuthMonitor,
} from '../src/services/sharepoint-monitor.js';
import { SseHub } from '../src/services/sse-hub.js';

const tempDirs: string[] = [];

function makeTempDir(prefix: string): string {
  const dir = mkdtempSync(path.join(tmpdir(), prefix));
  tempDirs.push(dir);
  return dir;
}

afterEach(() => {
  setSharePointAuthObserver(null);
  vi.restoreAllMocks();
  vi.unstubAllGlobals();
  while (tempDirs.length) {
    const dir = tempDirs.pop();
    if (dir) rmSync(dir, { recursive: true, force: true });
  }
});

function makeFakeFedAuth(expiryUnixSec: number): string {
  const FILETIME_EPOCH_OFFSET = 116444736000000000n;
  const issueTick = (BigInt(expiryUnixSec - 5 * 86_400) * 10_000_000n) + FILETIME_EPOCH_OFFSET;
  const expTick = (BigInt(expiryUnixSec) * 10_000_000n) + FILETIME_EPOCH_OFFSET;
  const xml = `<?xml version="1.0" encoding="utf-8"?><SP>V16,user@example.com,${issueTick},${expTick},0</SP>`;
  return Buffer.from(xml, 'utf8').toString('base64');
}

function makeFakeJwt(expUnixSec: number): string {
  const hdr = Buffer.from(JSON.stringify({ alg: 'RS256', typ: 'JWT' })).toString('base64url');
  const pay = Buffer.from(JSON.stringify({ exp: expUnixSec, sub: 'u1' })).toString('base64url');
  return `${hdr}.${pay}.sig`;
}

async function buildPptx(opts: {
  slide1Xml: string;
  slide2Xml?: string;
  notes1Xml?: string;
  diagram1Xml?: string;
  chart1Xml?: string;
  commentsXml?: string;
  commentAuthorsXml?: string;
  media?: Record<string, Buffer>;
  labelXml?: string;
}): Promise<Buffer> {
  const zip = new JSZip();
  const sldIds = ['<p:sldId id="256" r:id="rId1"/>'];
  const presRels = [
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide1.xml"/>',
  ];
  if (opts.slide2Xml) {
    sldIds.push('<p:sldId id="257" r:id="rId2"/>');
    presRels.push(
      '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide2.xml"/>',
    );
  }
  zip.file(
    'ppt/presentation.xml',
    `<p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><p:sldIdLst>${sldIds.join('')}</p:sldIdLst></p:presentation>`,
  );
  zip.file(
    'ppt/_rels/presentation.xml.rels',
    `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${presRels.join('')}</Relationships>`,
  );
  zip.file('ppt/slides/slide1.xml', opts.slide1Xml);
  if (opts.slide2Xml) zip.file('ppt/slides/slide2.xml', opts.slide2Xml);

  const slide1Rels: string[] = [];
  if (opts.notes1Xml) {
    zip.file('ppt/notesSlides/notesSlide1.xml', opts.notes1Xml);
    slide1Rels.push(
      '<Relationship Id="rN1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide" Target="../notesSlides/notesSlide1.xml"/>',
    );
  }
  if (opts.diagram1Xml) {
    zip.file('ppt/diagrams/data1.xml', opts.diagram1Xml);
    slide1Rels.push(
      '<Relationship Id="rD1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/diagramData" Target="../diagrams/data1.xml"/>',
    );
  }
  if (opts.chart1Xml) {
    zip.file('ppt/charts/chart1.xml', opts.chart1Xml);
    slide1Rels.push(
      '<Relationship Id="rC1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart1.xml"/>',
    );
  }
  if (opts.commentsXml) {
    zip.file('ppt/comments/comment1.xml', opts.commentsXml);
    slide1Rels.push(
      '<Relationship Id="rM1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="../comments/comment1.xml"/>',
    );
  }
  if (opts.commentAuthorsXml) {
    zip.file('ppt/commentAuthors.xml', opts.commentAuthorsXml);
  }
  if (slide1Rels.length) {
    zip.file(
      'ppt/slides/_rels/slide1.xml.rels',
      `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${slide1Rels.join('')}</Relationships>`,
    );
  }
  for (const [name, buf] of Object.entries(opts.media ?? {})) {
    zip.file(`ppt/media/${name}`, buf);
  }
  if (opts.labelXml) {
    zip.file('docMetadata/LabelInfo.xml', opts.labelXml);
  }
  return zip.generateAsync({ type: 'nodebuffer' });
}

async function extractPptxBuffer(buf: Buffer) {
  const zip = await JSZip.loadAsync(buf);
  return extractPptxDeep(
    zip,
    async (name) => (await zip.file(name)?.async('string')) ?? '',
    100_000,
  );
}

describe('PPTX deep extraction and structural diff', () => {
  it('joins runs per <a:p> paragraph and extracts notes, SmartArt, charts, and comments', async () => {
    expect(
      extractDrawingParagraphs(
        '<a:p><a:r><a:t>AI-driven </a:t></a:r><a:r><a:t>organisation</a:t></a:r></a:p><a:p><a:r><a:t>Q1 Plan</a:t></a:r></a:p>',
      ),
    ).toEqual(['AI-driven organisation', 'Q1 Plan']);

    // Bare <a:t> fallback remains supported for minimal fixtures
    expect(extractDrawingParagraphs('<p:sld><a:t>Slide &lt;2&gt;</a:t></p:sld>')).toEqual([
      'Slide <2>',
    ]);

    const buf = await buildPptx({
      slide1Xml: `<p:sld xmlns:p="http://p" xmlns:a="http://a"><p:cSld><p:spTree>
        <p:sp><p:txBody><a:p><a:r><a:t>Org </a:t></a:r><a:r><a:t>Structure</a:t></a:r></a:p></p:txBody></p:sp>
      </p:spTree></p:cSld></p:sld>`,
      notes1Xml: `<p:notes><p:cSld><p:spTree>
        <p:sp><p:nvSpPr><p:nvPr><p:ph type="sldNum"/></p:nvPr></p:nvSpPr><p:txBody><a:p><a:r><a:t>1</a:t></a:r></a:p></p:txBody></p:sp>
        <p:sp><p:txBody><a:p><a:r><a:t>Remind VP about budget</a:t></a:r></a:p></p:txBody></p:sp>
      </p:spTree></p:cSld></p:notes>`,
      diagram1Xml: `<dgm:dataModel><a:p><a:r><a:t>SmartArt Hub</a:t></a:r></a:p></dgm:dataModel>`,
      chart1Xml: `<c:chartSpace><c:chart><c:title><c:tx><c:rich><a:p><a:r><a:t>Revenue Growth</a:t></a:r></a:p></c:rich></c:tx></c:title><c:plotArea><c:barChart><c:ser><c:tx><c:v>Q1</c:v></c:tx><c:cat><c:strRef><c:strCache><c:pt idx="0"><c:v>SG</c:v></c:pt></c:strCache></c:strRef></c:cat><c:val><c:numRef><c:numCache><c:pt idx="0"><c:v>42.5</c:v></c:pt></c:numCache></c:numRef></c:val></c:ser></c:barChart></c:plotArea></c:chart></c:chartSpace>`,
      commentAuthorsXml: `<p:cmAuthorLst><p:cmAuthor id="7" name="Carol"/></p:cmAuthorLst>`,
      commentsXml: `<p:cmLst><p:cm authorId="7"><p:text>Please double check headcount</p:text></p:cm></p:cmLst>`,
    });

    const deep = await extractPptxBuffer(buf);
    expect(deep.text).toContain('Org Structure');
    expect(deep.text).toContain('[SmartArt] SmartArt Hub');
    expect(deep.text).toContain('[嵌入图表] 标题：Revenue Growth；Q1：SG=42.5');
    expect(deep.text).toContain('[演讲者备注] Remind VP about budget');
    expect(deep.text).not.toContain('[演讲者备注] 1');
    expect(deep.text).toContain('[批注] Carol：Please double check headcount');
    expect(deep.structure.slideCount).toBe(1);
    expect(deep.structure.notesCount).toBe(1);
    expect(deep.structure.commentsCount).toBe(1);
  });

  it('detects media, slide count, layout, and Purview label changes without xmlns false positives', async () => {
    const baseSlideA = `<p:sld xmlns:a="http://a" xmlns:p="http://p"><p:cSld><p:spTree>
      <p:sp><p:spPr><a:xfrm><a:off x="100" y="200"/><a:ext cx="500" cy="300"/></a:xfrm></p:spPr>
        <p:txBody><a:p><a:r><a:t>Same Title</a:t></a:r></a:p></p:txBody></p:sp>
    </p:spTree></p:cSld></p:sld>`;

    // Reordered xmlns attributes only (Mac <-> Windows Office resave)
    const reorderedXmlnsSlide = `<p:sld xmlns:p="http://p" xmlns:a="http://a"><p:cSld><p:spTree>
      <p:sp><p:spPr><a:xfrm><a:off x="100" y="200"/><a:ext cx="500" cy="300"/></a:xfrm></p:spPr>
        <p:txBody><a:p><a:r><a:t>Same Title</a:t></a:r></a:p></p:txBody></p:sp>
    </p:spTree></p:cSld></p:sld>`;

    // Genuine shape move
    const movedSlide = `<p:sld xmlns:a="http://a" xmlns:p="http://p"><p:cSld><p:spTree>
      <p:sp><p:spPr><a:xfrm><a:off x="900" y="600"/><a:ext cx="500" cy="300"/></a:xfrm></p:spPr>
        <p:txBody><a:p><a:r><a:t>Same Title</a:t></a:r></a:p></p:txBody></p:sp>
    </p:spTree></p:cSld></p:sld>`;

    const v1 = await extractPptxBuffer(
      await buildPptx({
        slide1Xml: baseSlideA,
        media: { 'image1.png': Buffer.from('img-v1') },
        labelXml: `<clbl:labelList><clbl:label id="lbl-1" enabled="0" method="Standard" removed="1"/></clbl:labelList>`,
      }),
    );
    const v2LabelOnly = await extractPptxBuffer(
      await buildPptx({
        slide1Xml: reorderedXmlnsSlide,
        media: { 'image1.png': Buffer.from('img-v1') },
        labelXml: `<clbl:labelList><clbl:label id="lbl-1" enabled="1" method="Standard" removed="0"/></clbl:labelList>`,
      }),
    );

    const labelChanges = diffPptxStructures(v1.structure, v2LabelOnly.structure, {
      addedLines: 0,
      removedLines: 0,
    });
    expect(labelChanges).toHaveLength(1);
    expect(labelChanges[0]?.category).toBe('label');
    expect(labelChanges[0]?.detail).toContain('启用');

    const v3VisualAndSlide = await extractPptxBuffer(
      await buildPptx({
        slide1Xml: movedSlide,
        slide2Xml: baseSlideA,
        media: {
          'image1.png': Buffer.from('img-v2-replaced-longer'),
          'image2.png': Buffer.from('brand-new-image'),
        },
        labelXml: `<clbl:labelList><clbl:label id="lbl-1" enabled="1" method="Standard" removed="0"/></clbl:labelList>`,
      }),
    );

    const richChanges = diffPptxStructures(v2LabelOnly.structure, v3VisualAndSlide.structure, {
      addedLines: 1,
      removedLines: 0,
    });
    const cats = richChanges.map((c) => c.category);
    expect(cats).toContain('slides');
    expect(cats).toContain('media');
    expect(cats).toContain('layout');
  });

  it('persists PPTX structure snapshots and narrates label-only diffs in analyzeDocumentDiff', async () => {
    const dir = makeTempDir('watchtower-pptx-');
    const stateDbPath = path.join(dir, 'state.db');
    initStateDb(stateDbPath);
    const pptxPath = path.join(dir, 'org.pptx');

    const slideXml = `<p:sld xmlns:p="http://p" xmlns:a="http://a"><p:cSld><p:spTree>
      <p:sp><p:txBody><a:p><a:r><a:t>Demo Org Chart</a:t></a:r></a:p></p:txBody></p:sp>
    </p:spTree></p:cSld></p:sld>`;
    const v1 = await buildPptx({
      slide1Xml: slideXml,
      labelXml: `<clbl:labelList><clbl:label id="lbl-1" enabled="0" removed="1"/></clbl:labelList>`,
    });
    const v2 = await buildPptx({
      slide1Xml: slideXml,
      labelXml: `<clbl:labelList><clbl:label id="lbl-1" enabled="1" method="Standard" removed="0"/></clbl:labelList>`,
    });

    const appSettings: AppSettings = {
      driveSources: [],
      defaultSilentDays: 7,
      hotspotWindowHours: 48,
      hotspotMinEdits: 2,
      maxDiffFileSizeMb: 20,
      autoEvictAfterDiff: false,
      llm: { enabled: false, baseUrl: '', model: '', apiKey: '' },
      webhook: { enabled: false, url: '', provider: 'generic' },
    };

    writeFileSync(pptxPath, v1);
    const db1 = openStateDb(stateDbPath, false);
    try {
      await analyzeDocumentDiff({
        stateDb: db1,
        item: {
          id: 99,
          name: 'org.pptx',
          path: '/Team Docs/org.pptx',
          ext: 'pptx',
          size: v1.length,
          modified_by: 'Alice',
          content_hash: 'h1',
        },
        localFilePath: pptxPath,
        settings: appSettings,
      });

      writeFileSync(pptxPath, v2);
      const second = await analyzeDocumentDiff({
        stateDb: db1,
        item: {
          id: 99,
          name: 'org.pptx',
          path: '/Team Docs/org.pptx',
          ext: 'pptx',
          size: v2.length,
          modified_by: 'Bob',
          content_hash: 'h2',
        },
        localFilePath: pptxPath,
        settings: appSettings,
      });

      expect(second.added_lines).toBe(0);
      expect(second.removed_lines).toBe(0);
      expect(second.structural_changes?.some((c) => c.category === 'label')).toBe(true);
      expect(second.summary.core_change).toContain('密级标签变更');
    } finally {
      db1.close();
    }
  });
});

describe('SharePoint auth expiry inspection, auto-renewal, and monitor', () => {
  it('parses expiry from JWT exp, Cookie-Editor JSON expirationDate, and FedAuth XML ticks', () => {
    const nowSec = 1_797_600_000;
    const expIn3Days = nowSec + 3 * 86_400;

    // 1. Bearer JWT
    const jwtInfo = inspectSharePointCredentialExpiry(
      { enabled: true, authMode: 'bearer', credential: `Bearer ${makeFakeJwt(expIn3Days)}` },
      nowSec,
    );
    expect(jwtInfo.expires_source).toBe('jwt_exp');
    expect(jwtInfo.expires_at).toBe(expIn3Days);
    expect(jwtInfo.remaining_sec).toBe(3 * 86_400);

    // 2. Cookie-Editor JSON with expirationDate (picks earliest auth cookie)
    const jsonCred = JSON.stringify([
      {
        domain: 'contoso.sharepoint.com',
        name: 'FedAuth',
        value: 'abc',
        expirationDate: nowSec + 10_000,
      },
      {
        domain: '.sharepoint.com',
        name: 'rtFa',
        value: 'xyz',
        expirationDate: nowSec + 50_000,
      },
    ]);
    const jsonInfo = inspectSharePointCredentialExpiry(
      { enabled: true, authMode: 'cookie', credential: jsonCred },
      nowSec,
    );
    expect(jsonInfo.expires_source).toBe('cookie_json');
    expect(jsonInfo.expires_at).toBe(nowSec + 10_000);

    // 3. Session Cookie-Editor JSON (no expirationDate) -> falls back to FedAuth Base64 <SP> FILETIME
    const fedAuth = makeFakeFedAuth(expIn3Days);
    const sessionJson = JSON.stringify([
      { domain: 'contoso.sharepoint.com', name: 'FedAuth', value: fedAuth, session: true },
    ]);
    const xmlInfo = inspectSharePointCredentialExpiry(
      { enabled: true, authMode: 'cookie', credential: sessionJson },
      nowSec,
    );
    expect(xmlInfo.expires_source).toBe('fedauth_xml');
    expect(xmlInfo.expires_at).toBe(expIn3Days);

    // 4. Raw Cookie string
    const rawInfo = inspectSharePointCredentialExpiry(
      { enabled: true, authMode: 'cookie', credential: `FedAuth=${fedAuth}; rtFa=old` },
      nowSec,
    );
    expect(rawInfo.expires_source).toBe('fedauth_xml');
    expect(rawInfo.expires_at).toBe(expIn3Days);
  });

  it('merges sliding Set-Cookie FedAuth/rtFa updates cleanly for JSON and raw Cookie formats', () => {
    const nowSec = 1_797_600_000;
    const jsonCred = JSON.stringify([
      { domain: 'contoso.sharepoint.com', name: 'FedAuth', value: 'oldFed', session: true },
      { domain: '.sharepoint.com', name: 'rtFa', value: 'oldRtFa', expirationDate: nowSec + 100 },
    ]);
    const mergedJson = mergeRenewedSetCookies(
      jsonCred,
      [
        'FedAuth=newFedToken; Path=/; Secure; HttpOnly; Max-Age=432000',
        'OtherCookie=ignored; Path=/',
        'rtFa=deleted; Max-Age=0',
      ],
      nowSec,
    );
    expect(mergedJson.updated).toBe(true);
    expect(mergedJson.names).toEqual(['FedAuth']);
    const parsed = JSON.parse(mergedJson.credential) as Array<Record<string, unknown>>;
    expect(parsed.find((c) => c.name === 'FedAuth')?.value).toBe('newFedToken');
    expect(parsed.find((c) => c.name === 'FedAuth')?.expirationDate).toBe(nowSec + 432000);
    expect(parsed.find((c) => c.name === 'rtFa')?.value).toBe('oldRtFa');

    const mergedRaw = mergeRenewedSetCookies(
      'FedAuth=oldFed; rtFa=oldRtFa',
      ['rtFa=freshRtFa; Path=/; Secure'],
      nowSec,
    );
    expect(mergedRaw.updated).toBe(true);
    expect(mergedRaw.credential).toBe('FedAuth=oldFed; rtFa=freshRtFa');
  });

  it('auto-renews cookies on Set-Cookie, alerts once per day on 401, and resets on credential update', async () => {
    const dir = makeTempDir('watchtower-sp-mon-');
    const stateDbPath = path.join(dir, 'state.db');
    const metaDbPath = path.join(dir, 'meta.db');
    initStateDb(stateDbPath);
    ensureMetaSchema(metaDbPath);

    withMetaDb(
      metaDbPath,
      (db) => {
        db.prepare(
          "INSERT INTO scopes(scope_key,root_id,display_name,web_url) VALUES ('s1',1,'Team Docs','https://contoso.sharepoint.com/sites/teamdocs')",
        ).run();
      },
      false,
    );

    const nowSec = Math.floor(Date.now() / 1000);
    const oldFed = makeFakeFedAuth(nowSec + 3600 * 12); // < 24h -> expiring_soon
    const newFed = makeFakeFedAuth(nowSec + 5 * 86_400); // 5 days -> valid

    // Also verify legacy 'feishu' webhook provider sanitizes cleanly to 'generic'
    withStateDb(stateDbPath, (db) => {
      db.prepare("INSERT OR REPLACE INTO app_settings(key,value_json,updated_at) VALUES ('settings',?,?)").run(
        JSON.stringify({
          webhook: {
            enabled: true,
            url: 'https://hooks.example.com/teams-alert',
            provider: 'feishu',
          },
          sharepoint: {
            enabled: true,
            authMode: 'cookie',
            credential: `FedAuth=${oldFed}; rtFa=r1`,
          },
        }),
        nowSec,
      );
    });
    const loaded = withStateDb(stateDbPath, loadSettings, true);
    expect(loaded.webhook.provider).toBe('generic');
    // Switch webhook to teams for alert testing
    withStateDb(stateDbPath, (db) =>
      saveSettings(db, { webhook: { enabled: true, url: 'https://hooks.example.com/teams', provider: 'teams' } }),
    );

    const hub = new SseHub();
    const broadcasts: SharePointAuthStatus[] = [];
    vi.spyOn(hub, 'broadcast').mockImplementation((event, data) => {
      if (event === 'sharepoint_auth_changed') {
        broadcasts.push(data as SharePointAuthStatus);
      }
    });

    const monitor = new SharePointAuthMonitor(stateDbPath, metaDbPath, hub);
    monitor.start();

    // Before probe: zero-network expiry already shows expiring_soon
    expect(monitor.getStatus().state).toBe('expiring_soon');

    // 1. Probe succeeds AND returns a sliding Set-Cookie -> auto-renews stored cookie to 5 days!
    vi.stubGlobal(
      'fetch',
      vi.fn(async (url: string) => {
        if (url.includes('/_api/web/currentuser')) {
          return new Response(JSON.stringify({ Title: 'Demo User', Email: 'demo@contoso.com' }), {
            status: 200,
          });
        }
        const headers = new Headers({ 'content-type': 'application/json' });
        headers.append('set-cookie', `FedAuth=${newFed}; Path=/; Secure; HttpOnly`);
        return new Response(JSON.stringify({ Title: 'Team Docs' }), { status: 200, headers });
      }),
    );

    const renewed = await monitor.checkNow({ notifyWebhook: false });
    expect(renewed.state).toBe('valid');
    expect(renewed.site_title).toBe('Team Docs');
    expect(renewed.user_title).toBe('Demo User');
    expect(renewed.last_renewed_at).toBeTruthy();
    const afterSettings = withStateDb(stateDbPath, loadSettings, true);
    expect(afterSettings.sharepoint?.credential).toContain(`FedAuth=${newFed}`);

    // 2. Next probe hits 401 -> marks expired + sends Teams webhook ONCE per day
    const webhookPayloads: string[] = [];
    vi.stubGlobal(
      'fetch',
      vi.fn(async (url: string, init?: RequestInit) => {
        if (url.includes('hooks.example.com')) {
          webhookPayloads.push(String(init?.body ?? ''));
          return new Response('1', { status: 200 });
        }
        return new Response('Unauthorized', { status: 401 });
      }),
    );

    const expired1 = await monitor.checkNow({ notifyWebhook: true });
    expect(expired1.state).toBe('expired');
    expect(webhookPayloads).toHaveLength(1);
    expect(webhookPayloads[0]).toContain('SharePoint 登录态已过期');

    // Repeating check on same day must NOT spam duplicate Webhook alerts
    const expired2 = await monitor.checkNow({ notifyWebhook: true });
    expect(expired2.state).toBe('expired');
    expect(webhookPayloads).toHaveLength(1);

    // 3. Saving a fresh credential immediately clears expired state (zero-network fingerprint reset)
    const freshFed = makeFakeFedAuth(nowSec + 6 * 86_400);
    const updated = withStateDb(stateDbPath, (db) =>
      saveSettings(db, {
        sharepoint: { enabled: true, authMode: 'cookie', credential: `FedAuth=${freshFed}; rtFa=r2` },
      }),
    );
    expect(computeSharePointAuthStatus(updated, null, nowSec).state).toBe('valid');
    monitor.stop();
    monitor.onSettingsUpdated(updated);
    expect(monitor.getStatus().state).toBe('valid');
    expect(broadcasts.length).toBeGreaterThanOrEqual(3);
  });
});
