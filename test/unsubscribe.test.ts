import { describe, expect, it } from 'vitest';
import { fakeGraph, makeCtx, on, run } from './helpers/graph.js';
import { parseMailto, parseUnsubscribeHeaders } from '../src/util/unsubscribe.js';

describe('parseUnsubscribeHeaders', () => {
  it('detects one-click https and mailto targets', () => {
    const info = parseUnsubscribeHeaders([
      { name: 'List-Unsubscribe', value: '<mailto:leave@list.example?subject=stop>, <https://list.example/u/abc>' },
      { name: 'list-unsubscribe-post', value: 'List-Unsubscribe=One-Click' },
    ]);
    expect(info.oneClick).toBe(true);
    expect(info.https).toEqual(['https://list.example/u/abc']);
    expect(info.mailto).toEqual([{ address: 'leave@list.example', subject: 'stop', body: 'unsubscribe' }]);
  });

  it('is not one-click without the Post header', () => {
    const info = parseUnsubscribeHeaders([{ name: 'List-Unsubscribe', value: '<https://list.example/u>' }]);
    expect(info.oneClick).toBe(false);
  });

  it('ignores plain http links and missing headers', () => {
    expect(parseUnsubscribeHeaders([{ name: 'List-Unsubscribe', value: '<http://x.example/u>' }]).https).toEqual([]);
    expect(parseUnsubscribeHeaders([])).toEqual({ https: [], mailto: [], oneClick: false });
  });
});

describe('parseMailto', () => {
  it('rejects non-mailto and invalid addresses', () => {
    expect(parseMailto('https://x.example')).toBeNull();
    expect(parseMailto('mailto:nobody')).toBeNull();
  });

  it('ignores malformed percent-encoding instead of throwing, and keeps the other links', () => {
    expect(parseMailto('mailto:%zz@list.example')).toBeNull();
    const info = parseUnsubscribeHeaders([{ name: 'List-Unsubscribe', value: '<mailto:%zz@list.example>, <https://list.example/u>' }]);
    expect(info).toEqual({ https: ['https://list.example/u'], mailto: [], oneClick: false });
  });
});

describe('a malformed List-Unsubscribe header in the inbox', () => {
  const from = (address: string) => ({ emailAddress: { address } });
  const header = (value: string) => ({ json: { internetMessageHeaders: [{ name: 'List-Unsubscribe', value }] } });
  const inbox = () =>
    makeCtx(
      fakeGraph(
        on('GET', '/me/mailFolders/inbox/messages', { json: { value: [{ id: 'bad', from: from('bad@x.com') }, { id: 'good', from: from('good@x.com') }] } }),
        on('GET', '/me/messages/bad', header('<mailto:%zz@x.com>')),
        on('GET', '/me/messages/good', header('<https://x.com/u>')),
      ).graph,
    );

  it('does not break mail_digest', async () => {
    const out = await run('mail_digest', {}, inbox());
    expect(out.groups.map((g: any) => [g.sampleIds[0], g.unsubscribe])).toEqual(expect.arrayContaining([['bad', 'none'], ['good', 'link']]));
  });

  it('does not break find_newsletters', async () => {
    const out = await run('find_newsletters', {}, inbox());
    expect(out.senders.map((s: any) => s.sampleMessageId)).toEqual(['good']);
  });
});
