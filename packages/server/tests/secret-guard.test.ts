import { describe, expect, it } from 'vitest';
// @ts-expect-error ESM utility script without declaration file
import { checkFilePath, scanFileContent } from '../../../scripts/secret-guard.mjs';

interface GuardHit {
  file: string;
  line: number;
  ruleId: string;
  label: string;
  sample: string;
}

describe('secret-guard pre-commit scanner', () => {
  it('blocks forbidden local database, env, private key, and cookie dump files', () => {
    const blocked = [
      'data/watchlist_state.db',
      'packages/server/test.sqlite',
      '.env.local',
      'certs/server.pem',
      'sharepoint-cookies.json',
      '.secret-guard.local.json',
    ];
    for (const file of blocked) {
      const hits = checkFilePath(file) as GuardHit[];
      expect(hits.length, `expected ${file} to be blocked`).toBeGreaterThan(0);
    }

    const allowed = [
      '.env.example',
      '.secret-guard.local.example.json',
      'packages/server/src/index.ts',
    ];
    for (const file of allowed) {
      expect(checkFilePath(file)).toHaveLength(0);
    }
  });

  it('catches API keys, SharePoint cookies, JWTs, real webhooks, private SharePoint tenants, and personal home paths', () => {
    const fakeOpenAiKey = 'sk-' + 'proj-ABCDEFGHIJ1234567890abcdef';
    const fakeFedAuth = 'FedAuth=' + 'ABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789+/=';
    const fakeJwt = [
      'eyJhbGciOiJSUzI1NiIsInR5cCI6IkpXVCJ9',
      'eyJzdWIiOiJ1c2VyMTIzNDU2Nzg5MCIsImV4cCI6MTc5OTk5OTk5OX0',
      'signaturePart1234567890',
    ].join('.');
    const fakeWebhook =
      'https://prod-01.southeastasia.logic.azure.com:443/workflows/' +
      'abcdef0123456789abcdef0123456789/triggers/manual';
    const fakeTenant = 'https://' + 'megacorp-my' + '.sharepoint.com/personal/jdoe';
    const fakeHome = '/' + 'Users' + '/' + 'johndoe99' + '/Documents/secret.txt';

    const sample = [
      `const key = "${fakeOpenAiKey}";`,
      `const cookie = "${fakeFedAuth}";`,
      `const jwt = "${fakeJwt}";`,
      `const hook = "${fakeWebhook}";`,
      `const sp = "${fakeTenant}";`,
      `const dir = "${fakeHome}";`,
    ].join('\n');

    const hits = scanFileContent('src/leak.ts', sample, {
      currentUsername: 'devperson88',
      extraTerms: ['SecretProjectX'],
    }) as GuardHit[];
    const ids = new Set(hits.map((h) => h.ruleId));

    expect(ids.has('openai-anthropic-key')).toBe(true);
    expect(ids.has('sharepoint-cookie-value')).toBe(true);
    expect(ids.has('raw-jwt')).toBe(true);
    expect(ids.has('real-webhook-url')).toBe(true);
    expect(ids.has('real-sharepoint-tenant')).toBe(true);
    expect(ids.has('personal-home-path')).toBe(true);

    // Also verifies Cookie-Editor JSON detection, current OS username, and custom local terms
    const jsonCookie = JSON.stringify(
      [{ name: 'FedAuth', value: 'A'.repeat(40), domain: 'contoso.sharepoint.com' }],
      null,
      2,
    );
    const jsonHits = scanFileContent('dump.json', jsonCookie, { currentUsername: '' }) as GuardHit[];
    expect(jsonHits.some((h) => h.ruleId === 'cookie-editor-json')).toBe(true);

    const extraHits = scanFileContent(
      'notes.ts',
      'const note = "owned by devperson88 on SecretProjectX";',
      { currentUsername: 'devperson88', extraTerms: ['SecretProjectX'] },
    ) as GuardHit[];
    expect(extraHits.some((h) => h.ruleId === 'current-os-username')).toBe(true);
    expect(extraHits.some((h) => h.ruleId === 'local-term-1')).toBe(true);
  });

  it('allows safe placeholders and explicit secret-guard:allow lines without false positives', () => {
    const clean = [
      'const sp = "https://contoso.sharepoint.com/sites/TeamDocs";',
      'const home = "/Users/username/Documents";',
      'const placeholder = "https://prod-xx.southeastasia.logic.azure.com/workflows/...";',
      `const testOnly = "${'sk-' + '1234567890abcdef1234567890'}"; // secret-guard:allow`,
    ].join('\n');

    const hits = scanFileContent('src/clean.ts', clean, { currentUsername: 'devperson88' }) as GuardHit[];
    expect(hits).toHaveLength(0);
  });
});
