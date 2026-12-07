import crypto from 'node:crypto';
import fs from 'node:fs';

const LOGIN = 'https://login.microsoftonline.com/common/oauth2/v2.0';
const GRAPH = 'https://graph.microsoft.com';
const INBOX = '/v1.0/me/mailFolders/inbox/messages';
const SCOPE = 'offline_access https://graph.microsoft.com/User.Read https://graph.microsoft.com/Mail.Read';
const SELECT = 'id,subject,from,receivedDateTime,bodyPreview';

export function createOutlook(config, tokenFile, http = fetch) {
  const pending = new Map();
  const refreshing = new Map();
  const configured = Boolean(config.clientId && config.clientSecret);

  function readAccounts() {
    try {
      return JSON.parse(fs.readFileSync(tokenFile, 'utf8'));
    } catch (err) {
      if (err.code === 'ENOENT') return [];
      throw err;
    }
  }

  function writeAccounts(accounts) {
    const temp = `${tokenFile}.tmp`;
    fs.writeFileSync(temp, JSON.stringify(accounts), { mode: 0o600 });
    fs.renameSync(temp, tokenFile);
  }

  function status() {
    const accounts = configured ? readAccounts().map(({ id, email }) => ({ id, email })) : [];
    return { configured, accounts };
  }

  function start(redirectUri) {
    if (!configured) throw new Error('Set up Outlook in config.json first. See docs/outlook.md.');
    const now = Date.now();
    for (const [state, request] of pending) {
      if (request.expires <= now) pending.delete(state);
    }
    const state = crypto.randomBytes(32).toString('base64url');
    const verifier = crypto.randomBytes(32).toString('base64url');
    pending.set(state, { redirectUri, verifier, expires: now + 600_000 });
    const query = new URLSearchParams({
      client_id: config.clientId, redirect_uri: redirectUri, response_type: 'code', scope: SCOPE,
      prompt: 'select_account', state, code_challenge_method: 'S256',
      code_challenge: crypto.createHash('sha256').update(verifier).digest('base64url'),
    });
    return { state, url: `${LOGIN}/authorize?${query}` };
  }

  async function token(fields) {
    const res = await http(`${LOGIN}/token`, {
      method: 'POST', redirect: 'error', signal: AbortSignal.timeout(20_000),
      body: new URLSearchParams({ client_id: config.clientId, client_secret: config.clientSecret, ...fields }),
    });
    const data = await res.json().catch(() => ({}));
    if (data.error === 'invalid_grant') throw new Error('Microsoft sign-in expired. Connect this account again.');
    if (!res.ok || !data.access_token) throw new Error(`Microsoft sign-in failed (HTTP ${res.status}).`);
    return {
      access: data.access_token, refresh: data.refresh_token,
      expires: Date.now() + (Number(data.expires_in) || 3600) * 1000,
    };
  }

  async function graph(url, access, prefer = 'IdType="ImmutableId"') {
    const res = await http(url, {
      headers: { Authorization: `Bearer ${access}`, Prefer: prefer },
      redirect: 'error', signal: AbortSignal.timeout(20_000),
    });
    if (res.status === 401) throw new Error('Microsoft rejected access. Connect this account again.');
    if (res.status === 403) throw new Error('Microsoft denied access to this mailbox.');
    if (!res.ok) throw new Error(`Microsoft Graph returned HTTP ${res.status}.`);
    return res.json();
  }

  async function finish({ code, state, browserState }) {
    const request = pending.get(state);
    if (!request || state !== browserState || request.expires <= Date.now()) {
      throw new Error('This Outlook sign-in expired. Start again from Connections.');
    }
    pending.delete(state);
    if (!code) throw new Error('Outlook sign-in was cancelled or Microsoft declined access.');
    const auth = await token({
      code, grant_type: 'authorization_code', redirect_uri: request.redirectUri, code_verifier: request.verifier,
    });
    if (!auth.refresh) throw new Error('Microsoft did not grant offline access. Connect this account again.');
    const profile = await graph(`${GRAPH}/v1.0/me?$select=id,mail,userPrincipalName`, auth.access);
    const email = profile.mail || profile.userPrincipalName;
    if (!profile.id || !email) throw new Error('Microsoft did not identify this mailbox.');
    await graph(`${GRAPH}${INBOX}?$select=id&$top=1`, auth.access);
    writeAccounts([...readAccounts().filter((account) => account.id !== profile.id), { id: profile.id, email, ...auth }]);
  }

  function disconnect(id) {
    writeAccounts(readAccounts().filter((account) => account.id !== id));
  }

  async function accessToken(id) {
    const account = configured && readAccounts().find((entry) => entry.id === id);
    if (!account) throw new Error('This Outlook account is disconnected.');
    if (account.expires > Date.now() + 60_000) return account.access;
    if (!refreshing.has(id)) {
      const request = (async () => {
        const renewed = await token({ grant_type: 'refresh_token', refresh_token: account.refresh, scope: SCOPE });
        const accounts = readAccounts();
        const current = accounts.find((entry) => entry.id === id);
        if (!current) throw new Error('This Outlook account is disconnected.');
        if (current.access !== account.access || current.refresh !== account.refresh) return current.access;
        Object.assign(current, renewed, { refresh: renewed.refresh || current.refresh });
        writeAccounts(accounts);
        return current.access;
      })().finally(() => refreshing.delete(id));
      refreshing.set(id, request);
    }
    return refreshing.get(id);
  }

  async function inbox(id, next = '') {
    const query = new URLSearchParams({ $select: SELECT, $top: '25', $orderby: 'receivedDateTime desc' });
    const url = new URL(next || `${GRAPH}${INBOX}?${query}`);
    const inboxPath = /^\/v1\.0\/me\/mailfolders(?:\/inbox|\('inbox'\))\/messages$/i;
    if (url.origin !== GRAPH || !inboxPath.test(url.pathname) || url.username || url.password) {
      throw new Error('Invalid Outlook inbox page.');
    }
    const page = await graph(url, await accessToken(id));
    return { messages: page.value, next: page['@odata.nextLink'] || '' };
  }

  async function message(id, messageId) {
    const mail = await graph(
      `${GRAPH}${INBOX}/${encodeURIComponent(messageId)}?$select=body`,
      await accessToken(id), 'IdType="ImmutableId", outlook.body-content-type="text"',
    );
    return { text: mail.body?.content || '' };
  }

  return { status, start, finish, disconnect, inbox, message };
}
