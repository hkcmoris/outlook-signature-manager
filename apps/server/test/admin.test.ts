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
import { PILOT_EMAIL } from '@outlook-signature-manager/shared';

import { createAdminApp } from '../src/admin/app.js';
import type { AdminIdentity } from '../src/admin/entra.js';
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

async function fixture(t: TestContext) {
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
    const server = createAdminApp(store, identity, assets, () => now).listen(0, '127.0.0.1');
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
