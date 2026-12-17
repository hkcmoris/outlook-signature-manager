import {
    deepStrictEqual,
    doesNotMatch,
    match,
    notStrictEqual,
    ok,
    strictEqual,
} from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { once } from 'node:events';
import { mkdirSync, mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { test, type TestContext } from 'node:test';
import { FORMS_EMAIL, PILOT_EMAIL, type Dashboard } from '@outlook-signature-manager/shared';

import { parseActivation, type ReadActivation } from '../src/admin/activation.js';
import { createAdminApp } from '../src/admin/app.js';
import type { AdminIdentity } from '../src/admin/entra.js';
import { groupId, MailboxDirectory } from '../src/signatures/directory.js';
import { SignatureStore } from '../src/signatures/store.js';

const origin = 'https://outlook.hgmann.local';
const admin = { 'X-Signature-Admin': '1' };
const dashboard = '/api/v1/dashboard';

function cookie(response: Response, maxAge: number): string {
    const header = response.headers.get('set-cookie');
    ok(header);
    match(header, /^__Host-[a-zA-Z0-9_-]+=[a-zA-Z0-9_-]{43};/);
    match(header, /; Path=\//);
    match(header, /; Secure/);
    match(header, /; HttpOnly/);
    match(header, /; SameSite=Lax/);
    doesNotMatch(header, /Domain=/i);
    ok(header.includes('Max-Age=' + maxAge + ';'));
    return header.split(';')[0];
}

async function fixture(
    t: TestContext,
    readActivation?: ReadActivation,
    directory?: Pick<MailboxDirectory, 'present'>,
) {
    const assets = mkdtempSync(join(tmpdir(), 'admin-fixture-'));
    mkdirSync(join(assets, 'assets'));
    for (const file of [
        'index.html',
        'secret.txt',
        'assets/index-abC09_.js',
        'assets/main-x.css',
        'assets/app.js.map',
    ]) {
        writeFileSync(join(assets, file), 'test');
    }
    let now = Date.parse('2026-12-16');
    const calls: { code: string; verifier: string; nonce: string }[] = [];
    const identity: AdminIdentity = {
        authorize(state, nonce, challenge) {
            return (
                'https://login.microsoftonline.com/authorize?' +
                new URLSearchParams({ state, nonce, challenge }).toString()
            );
        },
        redeem(code, verifier, nonce) {
            calls.push({ code, verifier, nonce });
            if (code === 'offline') return Promise.reject(new Error('Do not echo'));
            return Promise.resolve(code === 'authorized');
        },
    };
    const store = new SignatureStore('pilot', ':memory:', false, () => new Date(now));
    if (readActivation) store.registerEmptyForms();
    const server = createAdminApp(
        store,
        identity,
        assets,
        () => now,
        readActivation,
        directory,
    ).listen(0, '127.0.0.1');
    t.after(async () => {
        server.close();
        await once(server, 'close');
        store.close();
        rmSync(assets, { recursive: true, force: true });
    });
    await once(server, 'listening');
    const address = server.address();
    if (!address || typeof address === 'string') throw new Error('Missing port');
    const base = 'http://127.0.0.1:' + address.port;
    function request(
        path: string,
        headers: Record<string, string> = {},
        method = 'GET',
        body?: string,
    ) {
        return fetch(base + path, {
            method,
            headers,
            body,
            redirect: 'manual',
        });
    }
    async function login(previous = '') {
        const response = await request('/auth/login', { Cookie: previous });
        strictEqual(response.status, 302);
        const tx = cookie(response, 300);
        const { state, nonce, challenge } = Object.fromEntries(
            new URL(response.headers.get('location')!).searchParams,
        );
        return { tx, state, nonce, challenge, path: '/auth/callback?state=' + state };
    }
    async function signIn(previous = '') {
        const { tx, path } = await login(previous);
        const result = await request(path + '&code=authorized', {
            Cookie: tx,
            'Sec-Fetch-Site': 'cross-site',
        });
        strictEqual(result.status, 302);
        strictEqual(result.headers.get('location'), '/');
        const session = cookie(result, 1800);
        notStrictEqual(session, tx);
        return session;
    }
    return {
        store,
        request,
        login,
        calls,
        signIn,
        advance: (ms: number) => {
            now += ms;
        },
    };
}

void test('admin host only serves the app and built assets, with no local, bearer or add-in bypass', async (t) => {
    const { request } = await fixture(t);
    for (const path of ['/', '/?auth=denied', '/assets/index-abC09_.js', '/assets/main-x.css']) {
        const response = await request(path);
        strictEqual(response.status, 200);
        strictEqual(response.headers.get('cache-control'), 'no-store');
        strictEqual(response.headers.get('referrer-policy'), 'no-referrer');
        strictEqual(response.headers.get('x-content-type-options'), 'nosniff');
        strictEqual(response.headers.get('x-frame-options'), 'DENY');
        match(response.headers.get('content-security-policy')!, /frame-ancestors 'none'/);
    }
    for (const path of [
        '/secret.txt',
        '/assets/app.js.map',
        '/index.html',
        '/manifest.xml',
        '/api/v1/signature',
    ]) {
        strictEqual((await request(path, admin)).status, 404);
    }
    strictEqual((await request('/auth/session')).status, 401);
    strictEqual((await request(dashboard, { ...admin, Authorization: 'Bearer test' })).status, 401);
    strictEqual((await request('/auth/login', { 'Sec-Fetch-Site': 'cross-site' })).status, 403);
});

void test('callback is bound to the initiating browser, exact state, nonce and S256 verifier and cannot be replayed', async (t) => {
    const { request, login, calls } = await fixture(t);
    const a = await login();
    const b = await login();
    notStrictEqual(a.tx, b.tx);
    notStrictEqual(a.state, b.state);
    notStrictEqual(a.nonce, b.nonce);
    notStrictEqual(a.challenge, b.challenge);
    const callback = a.path + '&code=authorized';
    for (const wrong of ['', b.tx, a.tx + '; ' + b.tx]) {
        const response = await request(callback, { Cookie: wrong });
        strictEqual(response.headers.get('location'), '/?auth=expired');
    }
    strictEqual(calls.length, 0);
    const response = await request(callback, { Cookie: a.tx });
    strictEqual(response.headers.get('location'), '/');
    const session = cookie(response, 1800);
    notStrictEqual(session, a.tx);
    strictEqual(calls[0].nonce, a.nonce);
    strictEqual(createHash('sha256').update(calls[0].verifier).digest('base64url'), a.challenge);
    strictEqual(
        (await request(callback, { Cookie: a.tx })).headers.get('location'),
        '/?auth=expired',
    );
    strictEqual(calls.length, 1);
    strictEqual((await request('/auth/session', { Cookie: a.tx })).status, 401);
    deepStrictEqual(await (await request('/auth/session', { Cookie: session })).json(), {
        email: 'admin@hagemann.cz',
    });
});

void test('provider rejection, malformed response, failure and five-minute transaction expiry issue no session', async (t) => {
    const { login, request, advance, calls } = await fixture(t);
    for (const [query, reason] of [
        ['error=access_denied', 'denied'],
        ['code=other', 'denied'],
        ['code=offline', 'failed'],
        ['code=authorized&code=other', 'failed'],
        ['error=oops&code=authorized', 'failed'],
    ]) {
        const { tx, path } = await login();
        const response = await request(path + '&' + query, { Cookie: tx });
        strictEqual(response.headers.get('location'), '/?auth=' + reason);
        match(response.headers.get('set-cookie')!, /Expires=.*1970/);
        doesNotMatch(await response.text(), /Do not echo|authorized|offline/);
        strictEqual((await request('/auth/session', { Cookie: tx })).status, 401);
    }
    const { tx, path } = await login();
    advance(300_000);
    strictEqual(
        (await request(path + '&code=authorized', { Cookie: tx })).headers.get('location'),
        '/?auth=expired',
    );
    deepStrictEqual(
        calls.map((entry) => entry.code),
        ['other', 'offline'],
    );
});

void test('authorized API and logout require the admin header, writes require the exact HTTPS origin', async (t) => {
    const { request, signIn } = await fixture(t);
    const Cookie = await signIn();
    const headers = { ...admin, Cookie, Origin: origin, 'Content-Type': 'application/json' };
    strictEqual((await request(dashboard, { Cookie })).status, 403);
    strictEqual((await request(dashboard, { Cookie, ...admin })).status, 200);
    strictEqual((await request('/api/v1/signature', headers)).status, 404);
    const path = '/api/v1/accounts/' + encodeURIComponent(PILOT_EMAIL) + '/versions';
    const body = JSON.stringify({
        revision: 0,
        name: 'Test',
        source: 'web',
        newHtml: 'Example',
        replyHtml: null,
    });
    const invalidHeaders: Record<string, string>[] = [
        { Cookie, ...admin },
        { Cookie, Origin: origin },
        { ...headers, Origin: 'null' },
        { ...headers, Origin: origin + '.example.test' },
        { ...headers, 'Sec-Fetch-Site': 'cross-site' },
    ];
    for (const invalid of invalidHeaders) {
        strictEqual((await request(path, invalid, 'POST', body)).status, 403);
        strictEqual((await request('/auth/logout', invalid, 'POST')).status, 403);
    }
    strictEqual((await request(path, headers, 'POST', body)).status, 201);
    strictEqual((await request(path, headers, 'POST', body)).status, 409);
    const loggedOut = await request('/auth/logout', headers, 'POST');
    strictEqual(loggedOut.status, 204);
    match(loggedOut.headers.get('set-cookie')!, /Expires=.*1970/);
    strictEqual((await request(dashboard, headers)).status, 401);
    strictEqual((await request('/auth/session', headers)).status, 401);
});

void test('only authenticated admins see counters, verified empty forms remain gated independently', async (t) => {
    let reads = 0;
    const { request, signIn } = await fixture(t, () => {
        if (++reads === 2) return Promise.reject(new Error('offline'));
        return Promise.resolve({ automatic: reads - 1, manual: 1 });
    });
    strictEqual((await request(dashboard, admin)).status, 401);
    strictEqual(reads, 0);
    const headers = {
        ...admin,
        Cookie: await signIn(),
        Origin: origin,
        'Content-Type': 'application/json',
    };
    const view = async () => (await (await request(dashboard, headers)).json()) as Dashboard;
    const first = await view();
    deepStrictEqual(
        first.accounts.map((a) => a.email),
        [PILOT_EMAIL, FORMS_EMAIL],
    );
    const forms = first.accounts[1];
    strictEqual(first.accounts[0].activation, undefined);
    deepStrictEqual(forms.activation, { automatic: 0, manual: 1 });
    strictEqual(forms.status, 'verified');
    strictEqual(forms.eligible, false);
    strictEqual(forms.baselineId, null);
    strictEqual(forms.versions.length, 1);
    strictEqual(forms.verifiedId, forms.versions[0].id);
    strictEqual(forms.versions[0].replyHtml, null);
    strictEqual(forms.versions[0].newHtml, null);
    const offline = await view();
    strictEqual(offline.accounts[1].activation, null);
    strictEqual(offline.revision, first.revision);
    const post = (path: string, value: object) =>
        request(
            '/api/v1/' + path,
            headers,
            'POST',
            JSON.stringify({ revision: first.revision, ...value }),
        );
    const importPath = (email: string) => 'accounts/' + encodeURIComponent(email) + '/versions';
    const version = { name: 'Test', source: 'web', newHtml: 'Example', replyHtml: null };
    strictEqual((await post(importPath(FORMS_EMAIL), version)).status, 403);
    strictEqual((await post('campaign/assign', { email: FORMS_EMAIL })).status, 409);
    strictEqual((await post('campaign/assign', { group: forms.group })).status, 409);
    const saved = await post(importPath(PILOT_EMAIL), version);
    strictEqual(saved.status, 201);
    const next = (await saved.json()) as Dashboard;
    strictEqual(next.revision, first.revision + 1);
    strictEqual(next.accounts[0].versions.length, 1);
    deepStrictEqual(next.accounts[1], { ...forms, activation: { automatic: 2, manual: 1 } });
});

void test('a synced mailbox is visible only to the admin and never becomes a signature mutation target', async (t) => {
    const folder = mkdtempSync(join(tmpdir(), 'admin-directory-'));
    mkdirSync(join(folder, 'activity'));
    const syncedAt = '2026-12-16T00:00:00.000Z';
    const clock = () => Date.parse(syncedAt);
    const email = 'synced@example.test';
    const members = [PILOT_EMAIL, FORMS_EMAIL, email].map((address, index) => ({
        oid: 'deadbeef-0000-0000-0000-00000000000' + index,
        email: address,
        name: 'Test ' + index,
    }));
    writeFileSync(
        join(folder, 'roster.json'),
        JSON.stringify({ groupId, syncedAt, memberCount: 2, members }),
    );
    const writer = new MailboxDirectory(folder, 'writer', clock);
    const reader = new MailboxDirectory(folder, 'reader', clock);
    t.after(() => {
        reader.close();
        writer.close();
        rmSync(folder, { recursive: true, force: true });
    });
    writer.record(members[2].oid, email, 'auto');
    const { request, signIn, store } = await fixture(
        t,
        () => Promise.resolve({ automatic: 0, manual: 1 }),
        reader,
    );
    const before = store.dashboard();
    const anonymous = await request(dashboard, admin);
    strictEqual(anonymous.status, 401);
    ok(!(await anonymous.text()).includes(email));
    const Cookie = await signIn();
    strictEqual((await request(dashboard, { Cookie })).status, 403);
    const headers = { ...admin, Cookie, Origin: origin, 'Content-Type': 'application/json' };
    const response = await request(dashboard, headers);
    strictEqual(response.status, 200);
    const view = (await response.json()) as Dashboard;
    deepStrictEqual(view.directory, { syncedAt, memberCount: 2, stale: false });
    deepStrictEqual(
        view.accounts.map((account) => account.email),
        [PILOT_EMAIL, FORMS_EMAIL, email],
    );
    deepStrictEqual(view.accounts[1].activation, { automatic: 0, manual: 1 });
    const synced = view.accounts[2];
    strictEqual(synced.directoryOnly, true);
    strictEqual(synced.eligible, false);
    deepStrictEqual(synced.activity, { automaticAt: syncedAt, manualAt: null });
    doesNotMatch(JSON.stringify(view), /deadbeef/);

    const account = 'accounts/' + encodeURIComponent(email);
    const denied = async (path: string, value: object) => {
        const body = JSON.stringify({ revision: view.revision, ...value });
        strictEqual((await request('/api/v1/' + path, headers, 'POST', body)).status, 404, path);
    };
    await denied(account + '/versions', {
        name: 'Test',
        source: 'web',
        newHtml: 'Example',
        replyHtml: null,
    });
    await denied(account + '/versions/test/verify', {});
    await denied(account + '/resolve', { keep: 'baseline' });
    for (const action of ['assign', 'restore']) {
        await denied('campaign/' + action, { email });
        await denied('campaign/' + action, { group: synced.group });
    }
    deepStrictEqual(store.dashboard(), before);
    deepStrictEqual(await (await request(dashboard, headers)).json(), view);
});

void test('malformed or missing counter headers are never interpreted as zero', () => {
    const headers = { 'x-hagemann-probe-auto': '0', 'x-hagemann-probe-manual': '4' };
    deepStrictEqual(parseActivation(headers), { automatic: 0, manual: 4 });
    for (const bad of [undefined, '', '0, 1', '-1', '1.0', '9007199254740992', ['0']]) {
        strictEqual(parseActivation({ ...headers, 'x-hagemann-probe-auto': bad }), null);
        strictEqual(parseActivation({ ...headers, 'x-hagemann-probe-manual': bad }), null);
    }
});

void test('re-authentication rotates the session and reads do not extend its thirty-minute lifetime', async (t) => {
    const { request, signIn, advance } = await fixture(t);
    const first = await signIn();
    const second = await signIn(first);
    notStrictEqual(first, second);
    strictEqual((await request(dashboard, { Cookie: first, ...admin })).status, 401);
    advance(1_799_999);
    strictEqual((await request(dashboard, { Cookie: second, ...admin })).status, 200);
    advance(1);
    strictEqual((await request(dashboard, { Cookie: second, ...admin })).status, 401);
});
