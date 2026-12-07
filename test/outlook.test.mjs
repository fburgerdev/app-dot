import assert from 'node:assert/strict';
import crypto from 'node:crypto';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import test from 'node:test';
import { createOutlook } from '../server/outlook.js';

const config = { clientId: 'client', clientSecret: 'secret' };
const redirect = 'http://localhost:4317/api/outlook/callback';
const inbox = 'https://graph.microsoft.com/v1.0/me/mailFolders/inbox/messages';
const next = `${inbox}?$skip=25`;

test('Outlook connects multiple mailboxes and keeps their fetching and tokens separate', async (t) => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'dot-outlook-'));
  t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
  const file = path.join(dir, 'tokens.json');
  const calls = [];
  const http = async (target, options) => {
    const url = new URL(target);
    calls.push({ url, options });
    if (url.hostname === 'login.microsoftonline.com') {
      const code = options.body.get('code');
      if (code) {
        return Response.json({
          access_token: `access-${code}`, refresh_token: `refresh-${code}`, expires_in: code === 'work' ? 1 : 3600,
        });
      }
      assert.equal(options.body.get('refresh_token'), 'refresh-work');
      return Response.json({ access_token: 'access-work', refresh_token: 'rotated-work', expires_in: 3600 });
    }

    const mailbox = options.headers.Authorization.replace('Bearer access-', '');
    if (url.pathname === '/v1.0/me') return Response.json({ id: mailbox, mail: `${mailbox}@example.test` });
    if (url.pathname.endsWith('/id%2B%2F%3D')) {
      assert.match(options.headers.Prefer, /outlook.body-content-type="text"/);
      return Response.json({ body: { content: `Text from ${mailbox}` } });
    }
    return Response.json({
      value: [{ id: 'id+/=', subject: mailbox }],
      ...(url.searchParams.get('$skip') ? {} : { '@odata.nextLink': next }),
    });
  };
  const outlook = createOutlook(config, file, http);
  assert.deepEqual(outlook.status(), { configured: true, accounts: [] });

  for (const code of ['personal', 'work', 'personal']) {
    const { state, url } = outlook.start(redirect);
    const params = new URL(url).searchParams;
    assert.equal(params.get('state'), state);
    assert.equal(params.get('prompt'), 'select_account');
    assert.match(params.get('scope'), /Mail\.Read$/);
    await assert.rejects(outlook.finish({ code, state, browserState: 'different' }), /expired/);
    const start = calls.length;
    await outlook.finish({ code, state, browserState: state });
    const fields = calls[start].options.body;
    assert.equal(fields.get('redirect_uri'), redirect);
    assert.equal(
      crypto.createHash('sha256').update(fields.get('code_verifier')).digest('base64url'),
      params.get('code_challenge'),
    );
    await assert.rejects(outlook.finish({ code, state, browserState: state }), /expired/);
  }
  assert.deepEqual(outlook.status().accounts.sort((a, b) => a.id.localeCompare(b.id)), [
    { id: 'personal', email: 'personal@example.test' },
    { id: 'work', email: 'work@example.test' },
  ]);
  assert.deepEqual(await outlook.inbox('personal'), { messages: [{ id: 'id+/=', subject: 'personal' }], next });
  assert.deepEqual(await outlook.inbox('personal', next), { messages: [{ id: 'id+/=', subject: 'personal' }], next: '' });
  await assert.rejects(outlook.inbox('personal', 'https://example.test/'), /Invalid Outlook inbox page/);
  await assert.rejects(outlook.inbox('personal', 'https://graph.microsoft.com/v1.0/me/messages'), /Invalid Outlook inbox page/);

  const [work, message] = await Promise.all([outlook.inbox('work'), outlook.message('work', 'id+/=')]);
  assert.equal(work.messages[0].subject, 'work');
  assert.deepEqual(message, { text: 'Text from work' });
  assert.equal(calls.filter(({ options }) => options.body?.get('grant_type') === 'refresh_token').length, 1);
  assert.equal(JSON.parse(fs.readFileSync(file, 'utf8')).find((a) => a.id === 'work').refresh, 'rotated-work');

  outlook.disconnect('work');
  await assert.rejects(outlook.inbox('work'), /disconnected/);
  assert.deepEqual(createOutlook(config, file, http).status().accounts, [{ id: 'personal', email: 'personal@example.test' }]);
});
