import { deepStrictEqual, strictEqual, throws } from 'node:assert/strict';
import { once } from 'node:events';
import { mkdirSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { test, type TestContext } from 'node:test';
import { generateKeyPair, SignJWT, type JWTPayload } from 'jose';
import { PF_HTML, PILOT_EMAIL, type Dashboard } from '@outlook-signature-manager/shared';
import { createApp } from '../src/app.js';
import { createHandler, type ComposeItem } from '../src/addin/handler.js';
import { getBooleanEnv } from '../src/config/env.js';
import { pilotAuthenticator, type Authenticate } from '../src/signatures/identity.js';
import { SignatureStore } from '../src/signatures/store.js';

const admin = { 'X-Signature-Admin': '1', 'Content-Type': 'application/json' };
const email = PILOT_EMAIL;
const accountPath = '/accounts/' + encodeURIComponent(email) + '/versions';
const sample = { name: 'OM', source: 'web', newHtml: '<p>New</p>', replyHtml: '<b>Reply</b>' };

async function serve(t: TestContext, store: SignatureStore, auth?: Authenticate, assets?: string) {
    const server = createApp(store, auth, assets).listen(0, '127.0.0.1');
    t.after(async () => {
        server.close();
        await once(server, 'close');
        store.close();
    });
    await once(server, 'listening');
    const address = server.address();
    if (!address || typeof address === 'string') throw new Error('Missing port');
    const origin = 'http://127.0.0.1:' + address.port;
    const base = origin + '/api/v1';
    return {
        origin,
        base,
        post: (path: string, body: object) =>
            fetch(base + path, { method: 'POST', headers: admin, body: JSON.stringify(body) }),
    };
}

void test('server flags reject invalid values instead of silently enabling the admin server', () => {
    for (const name of ['ADDIN_ONLY', 'PF_EXCHANGE_CLEARED']) {
        strictEqual(getBooleanEnv(name, {}), false);
        strictEqual(getBooleanEnv(name, { [name]: 'false' }), false);
        strictEqual(getBooleanEnv(name, { [name]: 'true' }), true);
        for (const value of ['', '1', 'true ', 'TRUE', 'yes', 'on']) {
            throws(() => getBooleanEnv(name, { [name]: value }), /Invalid/);
        }
    }
});

void test('add-in-only serves just Outlook assets and authenticated pilot signatures without writes', async (t) => {
    const dir = mkdtempSync(join(tmpdir(), 'signature-addin-'));
    const path = join(dir, 'pilot.sqlite');
    let now = new Date('2027-01-09T22:59:59Z');
    const reader = () => new SignatureStore('pilot', path, true, () => now, true);
    throws(() => new SignatureStore('demo', path, true, () => now, true), /pilot/);
    throws(reader);
    const initial = new SignatureStore('pilot', path, true, () => now);
    const pending = initial.change(0, {
        action: 'import',
        email,
        input: { ...sample, source: 'web' },
    });
    const version = pending.accounts[0].versions[0].id;
    initial.change(1, { action: 'verify', email, version });
    initial.change(2, { action: 'assign', target: { email } });
    initial.close();
    const saved = readFileSync(path);
    const store = reader();
    const { base, post, origin } = await serve(
        t,
        store,
        (token) => Promise.resolve(token === 'test'),
        dir,
    );
    t.after(() => rmSync(dir, { recursive: true, force: true }));

    mkdirSync(join(dir, 'addin'));
    mkdirSync(join(dir, '.well-known'));
    for (const asset of [
        '/manifest.xml',
        '/addin/runtime.html',
        '/addin/runtime.js',
        '/addin/icon.bmp',
        '/.well-known/microsoft-officeaddins-allowed.json',
    ]) {
        writeFileSync(join(dir, asset), 'test');
        strictEqual((await fetch(origin + asset)).status, 200);
        strictEqual((await fetch(origin + asset, { method: 'HEAD' })).status, 200);
    }
    writeFileSync(join(dir, 'addin/other.txt'), 'private');
    for (const route of [
        '/',
        '/index.html',
        '/api/health',
        '/api/v1/dashboard',
        '/api/v1/signature/',
        '/addin/other.txt',
        '/pilot.sqlite',
        '/addin/runtime.js.map',
    ]) {
        strictEqual((await fetch(origin + route, { headers: admin })).status, 404, route);
    }
    for (const route of [
        accountPath,
        accountPath + '/' + version + '/verify',
        '/accounts/' + email + '/resolve',
        '/campaign/assign',
        '/campaign/restore',
        '/campaign/end',
        '/signature',
    ]) {
        strictEqual((await post(route, { revision: 3, email })).status, 404, route);
    }
    throws(() => store.change(3, { action: 'end' }), /čtení/);
    const signature = base + '/signature?mode=new&sender=';
    const headers = { Authorization: 'Bearer test' };
    for (const event of ['applied-new', 'applied-reply']) {
        const ack = base + '/signature?event=' + event;
        strictEqual((await fetch(ack)).status, 401);
        strictEqual((await fetch(ack, { headers })).status, 204);
        strictEqual((await fetch(ack + '&mode=new', { headers })).status, 400);
        strictEqual((await fetch(ack + '&event=' + event, { headers })).status, 400);
    }
    strictEqual((await fetch(base + '/signature?event=unknown', { headers })).status, 400);
    strictEqual((await fetch(signature + email, { headers: admin })).status, 401);
    strictEqual((await fetch(signature + 'other@example.test', { headers })).status, 204);
    deepStrictEqual(await (await fetch(signature + email, { headers })).json(), {
        html: sample.newHtml + PF_HTML,
    });
    now = new Date('2027-01-09T23:00:00Z');
    deepStrictEqual(await (await fetch(signature + email, { headers })).json(), {
        html: sample.newHtml,
    });
    deepStrictEqual(readFileSync(path), saved);
});

void test('admin routes are loopback only, reject foreign origins, accidental proxies, malformed input and stale writes', async (t) => {
    const { base, post } = await serve(
        t,
        new SignatureStore('pilot', ':memory:', false, () => new Date('2026-12-15')),
    );
    for (const headers of [
        {},
        { ...admin, Origin: 'https://example.test' },
        { ...admin, 'X-Forwarded-For': '127.0.0.1' },
    ]) {
        strictEqual((await fetch(base + '/dashboard', { headers })).status, 403);
    }
    const dashboard = await fetch(base + '/dashboard', { headers: admin });
    strictEqual(dashboard.headers.get('cache-control'), 'no-store');
    const data = (await dashboard.json()) as Dashboard;
    strictEqual(data.accounts.length, 1);
    strictEqual(data.accounts[0].status, 'missing');
    strictEqual((await post(accountPath, { revision: 0 })).status, 422);
    strictEqual((await post(accountPath, { ...sample, revision: 0 })).status, 201);
    strictEqual((await post(accountPath, { ...sample, revision: 0 })).status, 409);
    strictEqual(
        (await post('/campaign/assign', { revision: 1, email, group: 'Pilot' })).status,
        422,
    );
    strictEqual((await post('/campaign/assign', { revision: 1, email })).status, 409);
    strictEqual((await fetch(base + '/signature?sender=' + email + '&mode=new')).status, 204);
    const bad = await fetch(base + accountPath, {
        method: 'POST',
        headers: admin,
        body: '{"name":"never echoed"',
    });
    strictEqual(bad.status, 400);
    strictEqual((await bad.text()).includes('never echoed'), false);
});

void test('Entra validation binds the delegated Office token to one tenant, API and pilot object', async () => {
    const tid = '00000000-0000-4000-8000-000000000001';
    const aud = '00000000-0000-4000-8000-000000000002';
    const oid = '00000000-0000-4000-8000-000000000003';
    const keys = await generateKeyPair('RS256');
    const auth = pilotAuthenticator(tid, aud, oid, () => Promise.resolve(keys.publicKey))!;
    const sign = (overrides: JWTPayload, privateKey = keys.privateKey) =>
        new SignJWT({
            tid,
            aud,
            oid,
            iss: 'https://login.microsoftonline.com/' + tid + '/v2.0',
            sub: 'test',
            azp: 'bc59ab01-8403-45c6-8796-ac3ef710b3e3',
            ver: '2.0',
            scp: 'access_as_user',
            nbf: Math.floor(Date.now() / 1000) - 10,
            exp: Math.floor(Date.now() / 1000) + 90,
            ...overrides,
        })
            .setProtectedHeader({ alg: 'RS256' })
            .setIssuedAt()
            .sign(privateKey);
    strictEqual(await auth(await sign({})), true);
    for (const invalid of [
        { oid: aud, preferred_username: email },
        { tid: aud },
        { aud: oid },
        { iss: 'https://example.test' },
        { azp: oid },
        { exp: 1 },
        { scp: 'no_access_as_user' },
        { ver: '1.0' },
    ]) {
        strictEqual(await auth(await sign(invalid)), false);
    }
    strictEqual(await auth(await sign({}, (await generateKeyPair('RS256')).privateKey)), false);
});

void test('Office event through HTTP serves only verified pilot, once per compose, re-evaluates the deadline and does not rewrite a saved draft', async (t) => {
    let now = new Date('2027-01-09T22:59:59Z');
    const store = new SignatureStore('pilot', ':memory:', true, () => now);
    const { base, post, origin } = await serve(t, store, (token) =>
        Promise.resolve(token === 'local-test'),
    );
    const signature = base + '/signature?sender=' + email + '&mode=new';
    strictEqual((await fetch(signature)).status, 401);
    const headers = { Authorization: 'Bearer local-test' };
    const pending = await post(accountPath, { ...sample, revision: 0 });
    const { accounts } = (await pending.json()) as Dashboard;
    const id = accounts[0].versions[0].id;
    let sender = email;
    let composeType = 'newMail';
    let body = 'Native';
    let writes = 0;
    const item: ComposeItem = {
        getComposeTypeAsync: (done) =>
            done({ status: 'succeeded', value: { composeType, coercionType: 'html' } }),
        from: {
            getAsync: (done) => done({ status: 'succeeded', value: { emailAddress: sender } }),
        },
        body: {
            setSignatureAsync(html, _options, done) {
                body = html;
                writes++;
                done({ status: 'succeeded', value: undefined });
            },
        },
    };
    const handler = createHandler({
        item: () => item,
        token: () => Promise.resolve('local-test'),
        request: fetch,
        origin,
    });
    const run = () => new Promise<void>((resolve) => handler({ completed: resolve }));
    await run();
    strictEqual(writes, 0);
    strictEqual((await post(accountPath + '/' + id + '/verify', { revision: 1 })).status, 200);
    strictEqual((await post('/campaign/assign', { email, revision: 2 })).status, 200);
    const response = await fetch(signature, { headers });
    deepStrictEqual(await response.json(), { html: sample.newHtml + PF_HTML });
    strictEqual(response.headers.get('cache-control'), 'no-store');
    await run();
    strictEqual(body, sample.newHtml + PF_HTML);
    const saved = body;
    sender = 'other@example.test';
    await run();
    strictEqual(writes, 1);
    sender = email;
    await run();
    strictEqual(body, saved);
    composeType = 'reply';
    await run();
    strictEqual(body, sample.replyHtml + PF_HTML);
    now = new Date('2027-01-09T23:00:00Z');
    composeType = 'newMail';
    await run();
    strictEqual(body, sample.newHtml);
    composeType = 'forward';
    await run();
    strictEqual(body, sample.replyHtml);
    strictEqual(saved, sample.newHtml + PF_HTML);
    strictEqual((await post('/campaign/assign', { email, revision: 4 })).status, 409);
});
