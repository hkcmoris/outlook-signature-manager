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
import {
    FORMS_EMAIL,
    LUCIE_EMAIL,
    PF_END,
    PILOT_EMAIL,
    type Dashboard,
    type RoamingSnapshot,
    type RoamingStatus,
} from '@outlook-signature-manager/shared';

import { parseActivation, type ReadActivation } from '../src/admin/activation.js';
import { createAdminApp } from '../src/admin/app.js';
import type { ReadStatus } from '../src/routes/signatureRouter.js';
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
    readRoaming?: ReadStatus,
    mode: Dashboard['mode'] = 'pilot',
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
    const store = new SignatureStore(mode, ':memory:', false, () => new Date(now));
    if (readActivation) store.registerEmptyForms();
    const server = createAdminApp(
        store,
        identity,
        assets,
        () => now,
        readActivation,
        directory,
        readRoaming,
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

void test('only authenticated pilot dashboards include the owner roaming status before directory enrichment', async (t) => {
    const status: RoamingStatus = {
        state: 'consent',
        attemptedAt: '2026-12-16T00:00:00.000Z',
        syncedAt: null,
        snapshot: null,
    };
    const presented: (RoamingStatus | undefined)[] = [];
    let reads = 0;
    const readRoaming = () => {
        if (++reads > 1) throw new Error('private');
        return status;
    };
    const { request, signIn, store } = await fixture(
        t,
        () => Promise.resolve({ automatic: 0, manual: 0 }),
        {
            present(state) {
                presented.push(
                    state.accounts.find((account) => account.email === PILOT_EMAIL)?.roaming,
                );
                return state;
            },
        },
        readRoaming,
    );
    const before = store.dashboard();
    strictEqual((await request(dashboard, admin)).status, 401);
    const Cookie = await signIn();
    strictEqual((await request(dashboard, { Cookie })).status, 403);
    strictEqual(reads, 0);
    const view = async () =>
        (await (await request(dashboard, { Cookie, ...admin })).json()) as Dashboard;
    const first = await view();
    deepStrictEqual(presented, [status]);
    deepStrictEqual(
        first.accounts.map((account) => [account.email, account.roaming]),
        [
            [PILOT_EMAIL, status],
            [FORMS_EMAIL, undefined],
        ],
    );
    const second = await view();
    deepStrictEqual(second.accounts[0].roaming, {
        state: 'error',
        attemptedAt: null,
        syncedAt: null,
        snapshot: null,
    });
    deepStrictEqual(store.dashboard(), before);
    const demo = await fixture(t, undefined, undefined, readRoaming, 'demo');
    const response = await demo.request(dashboard, { Cookie: await demo.signIn(), ...admin });
    strictEqual(response.status, 200);
    doesNotMatch(await response.text(), /"roaming"/);
    strictEqual(reads, 2);
});

void test('consent trial is visible only for the exact directory account on a fresh authorized dashboard', async (t) => {
    let stale = false;
    const calls: string[] = [];
    const status: RoamingStatus = {
        state: 'consent',
        snapshot: null,
        attemptedAt: '2026-12-17T11:00:00Z',
        syncedAt: null,
    };
    const { request, signIn } = await fixture(
        t,
        undefined,
        {
            present(state) {
                const members = [LUCIE_EMAIL, 'someone@example.test'].map((email) => ({
                    ...state.accounts[0],
                    email,
                    directoryOnly: true,
                    roaming: undefined,
                }));
                return {
                    ...state,
                    directory: { syncedAt: status.attemptedAt, memberCount: 2, stale },
                    accounts: [...state.accounts, ...members],
                };
            },
        },
        (email) => {
            calls.push(email);
            return email === LUCIE_EMAIL ? status : undefined;
        },
    );
    strictEqual((await request(dashboard, admin)).status, 401);
    deepStrictEqual(calls, []);
    const Cookie = await signIn();
    const view = async () =>
        (await (await request(dashboard, { ...admin, Cookie })).json()) as Dashboard;
    const visible = (await view()).accounts.filter((a) => a.roaming);
    deepStrictEqual(
        visible.map((a) => [a.email, a.roaming]),
        [[LUCIE_EMAIL, status]],
    );
    stale = true;
    deepStrictEqual(
        (await view()).accounts.filter((a) => a.roaming),
        [],
    );
    deepStrictEqual(calls, [PILOT_EMAIL, LUCIE_EMAIL, PILOT_EMAIL]);
});

void test('fresh admin dashboards merge group summaries by email without fetching signature bodies', async (t) => {
    const employee = 'employee@example.test';
    const syncedAt = '2026-12-17T11:00:00Z';
    const loaded: RoamingStatus = {
        state: 'ok',
        automatic: true,
        detailDigest: 'a'.repeat(64),
        attemptedAt: syncedAt,
        syncedAt,
        snapshot: null,
    };
    const waiting: RoamingStatus = {
        state: 'waiting',
        automatic: true,
        attemptedAt: null,
        syncedAt: null,
        snapshot: null,
    };
    let stale = false;
    let lists = 0;
    let details = 0;
    const { request, signIn, store } = await fixture(
        t,
        () => Promise.resolve({ automatic: 0, manual: 0 }),
        {
            present(state) {
                return {
                    ...state,
                    directory: { syncedAt, memberCount: 2, stale },
                    accounts: [
                        ...state.accounts,
                        { ...state.accounts[0], email: employee, directoryOnly: true },
                    ],
                };
            },
        },
        {
            list() {
                lists++;
                return new Map([
                    [employee, loaded],
                    [PILOT_EMAIL, waiting],
                    ['removed@example.test', { ...loaded, detailDigest: 'b'.repeat(64) }],
                ]);
            },
            detail() {
                details++;
                throw new Error('Signature content must only be read on demand');
            },
        },
    );
    const before = store.dashboard();
    strictEqual((await request(dashboard, admin)).status, 401);
    const Cookie = await signIn();
    strictEqual((await request(dashboard, { Cookie })).status, 403);
    strictEqual(lists, 0);
    const view = async () => {
        const response = await request(dashboard, { ...admin, Cookie });
        strictEqual(response.status, 200);
        const body = await response.text();
        doesNotMatch(body, /removed@example|b{64}|"signatures"|"preview"/);
        return (JSON.parse(body) as Dashboard).accounts;
    };
    deepStrictEqual(
        (await view()).map((account) => [account.email, account.roaming]),
        [
            [PILOT_EMAIL, waiting],
            [FORMS_EMAIL, undefined],
            [employee, loaded],
        ],
    );
    stale = true;
    strictEqual(
        (await view()).some((account) => account.roaming),
        false,
    );
    strictEqual(lists, 1);
    strictEqual(details, 0);
    deepStrictEqual(store.dashboard(), before);
});

void test('only an authenticated, same-origin admin can queue the exact PF test without publishing an add-in version', async (t) => {
    const jobs: string[] = [];
    const { request, signIn, store } = await fixture(
        t,
        undefined,
        { present: (state) => state },
        {
            list: () => new Map(),
            detail: () => undefined,
            trial: {
                status: () => ({ state: 'ready' }),
                queue: (hash) => {
                    jobs.push(hash);
                },
            },
        },
    );
    const before = store.dashboard();
    const path = '/api/v1/campaign/assign';
    const body = { action: 'test-roaming-pf', email: LUCIE_EMAIL, digest: 'c'.repeat(64) };
    const headers = { ...admin, Origin: origin, 'Content-Type': 'application/json' };
    const payload = JSON.stringify(body);
    strictEqual((await request(path, headers, 'POST', payload)).status, 401);
    const auth = { ...headers, Cookie: await signIn() };
    strictEqual(
        (await request(path, { ...auth, Origin: 'https://example.test' }, 'POST', payload)).status,
        403,
    );
    for (const change of [
        { email: PILOT_EMAIL },
        { digest: 'bad' },
        { group: 'all' },
        { html: 'bad' },
        { action: 'start-roaming-pf' },
        { action: 'restore-roaming-pf' },
        { action: 'other' },
    ]) {
        strictEqual(
            (await request(path, auth, 'POST', JSON.stringify({ ...body, ...change }))).status,
            403,
        );
    }
    deepStrictEqual(jobs, []);
    strictEqual((await request(path, auth, 'POST', payload)).status, 200);
    deepStrictEqual(jobs, [body.digest]);
    deepStrictEqual(store.dashboard(), before);
});

void test('only the authorized Lucie campaign can switch defaults and restoration survives a manual end', async (t) => {
    const calls: string[] = [];
    const digest = 'd'.repeat(64);
    const summary: RoamingStatus = {
        state: 'ok',
        attemptedAt: null,
        syncedAt: null,
        snapshot: null,
        detailDigest: digest,
    };
    const campaign = { state: 'queued', endsAt: PF_END, offline: true, baseline: digest } as const;
    const { request, signIn, store } = await fixture(
        t,
        undefined,
        {
            present(state) {
                return {
                    ...state,
                    directory: { syncedAt: null, memberCount: 2, stale: false },
                    accounts: [
                        ...state.accounts,
                        { ...state.accounts[0], email: LUCIE_EMAIL, directoryOnly: true },
                    ],
                };
            },
        },
        {
            list: () =>
                new Map([
                    [LUCIE_EMAIL, summary],
                    [PILOT_EMAIL, summary],
                ]),
            detail: () => undefined,
            campaign: {
                status: () => campaign,
                start: (hash) => calls.push('start ' + hash),
                restore: (hash) => calls.push('restore ' + hash),
            },
            trial: {
                status: () => ({ state: 'ready' }),
                queue: () => calls.push('unexpected trial'),
            },
        },
    );
    const before = store.dashboard();
    const path = '/api/v1/campaign/assign';
    const headers = { ...admin, Origin: origin, 'Content-Type': 'application/json' };
    const start = { action: 'start-roaming-pf', email: LUCIE_EMAIL, digest };
    const restore = { ...start, action: 'restore-roaming-pf' };
    const auth = { ...headers, Cookie: await signIn() };
    const post = (body: object) => request(path, auth, 'POST', JSON.stringify(body));
    for (const body of [start, restore]) {
        const payload = JSON.stringify(body);
        strictEqual((await request(path, headers, 'POST', payload)).status, 401);
        strictEqual(
            (await request(path, { ...auth, Origin: 'null' }, 'POST', payload)).status,
            403,
        );
        strictEqual((await request(path + '?group=all', auth, 'POST', payload)).status, 403);
        for (const extra of [
            { email: PILOT_EMAIL },
            { email: FORMS_EMAIL },
            { digest: digest.toUpperCase() },
            { digest: digest.slice(1) },
            { digest: [digest] },
            { revision: before.revision },
            { group: 'all' },
            { action: 'test-roaming-pf' },
        ]) {
            strictEqual((await post({ ...body, ...extra })).status, 403);
        }
    }
    deepStrictEqual(calls, []);
    const response = await post(start);
    strictEqual(response.status, 200);
    const view = (await response.json()) as Dashboard;
    strictEqual(view.accounts[0].roaming?.pfCampaign, undefined);
    deepStrictEqual(view.accounts[1].roaming?.pfCampaign, campaign);
    strictEqual(view.accounts[1].roaming?.pfTrial, undefined);
    deepStrictEqual(store.dashboard(), before);
    store.change(before.revision, { action: 'end' });
    const ended = store.dashboard();
    strictEqual((await post(start)).status, 403);
    strictEqual((await post(restore)).status, 200);
    deepStrictEqual(calls, ['start ' + digest, 'restore ' + digest]);
    deepStrictEqual(store.dashboard(), ended);
});

void test('group PF previews and commands require an exact same-origin administrator request and stay separate from assignments', async (t) => {
    const calls: unknown[] = [];
    const reads: string[] = [];
    const digest = 'a'.repeat(64);
    const original: RoamingSnapshot = {
        digest,
        createdAt: '2026-12-17T12:00:00Z',
        newMessage: 'Private',
        replyAndForward: '',
        signatures: [],
    };
    const preview = { original, planned: { ...original, newMessage: 'Private PF 2027' } };
    let stale = false;
    const summary = () => ({
        revision: 15 + calls.length,
        endsAt: PF_END,
        stale,
        enabled: true,
        ended: false,
        rows: [
            {
                email: PILOT_EMAIL,
                name: 'Pilot',
                migrated: true,
                digest,
                member: true,
                variant: 'cz' as const,
                exchange: 'ready' as const,
                state: 'active' as const,
                approved: true,
                verified: true,
                connected: true,
                selected: true,
                manualStop: false,
            },
        ],
    });
    const { request, signIn, store } = await fixture(
        t,
        undefined,
        {
            present: (state) => ({
                ...state,
                directory: { stale, memberCount: 1, syncedAt: null },
            }),
        },
        {
            list: () => new Map(),
            detail: () => undefined,
            groupPf: {
                dashboard: summary,
                preview(hash) {
                    reads.push(hash);
                    return stale ? undefined : preview;
                },
                command: (body) => {
                    calls.push(body);
                },
            },
        },
    );
    const path = '/api/v1/campaign/assign';
    const headers = { ...admin, Origin: origin, 'Content-Type': 'application/json' };
    const marker = { 'X-Signature-Admin': '1;group-pf=' + digest };
    const start = { action: 'group-pf', operation: 'start-group', revision: 15, targets: [] };
    const payload = JSON.stringify(start);
    strictEqual((await request(dashboard, marker)).status, 401);
    strictEqual((await request(path, headers, 'POST', payload)).status, 401);
    const auth = { ...headers, Cookie: await signIn() };
    const detail = { ...auth, ...marker };
    strictEqual((await request(dashboard, detail, 'HEAD')).status, 403);
    strictEqual((await request(dashboard + '?extra=true', detail)).status, 403);
    strictEqual((await request(dashboard, { ...detail, Origin: 'null' })).status, 403);
    strictEqual(
        (
            await request(dashboard, {
                ...detail,
                'X-Signature-Admin': '1;group-pf=' + digest.toUpperCase(),
            })
        ).status,
        403,
    );
    strictEqual((await request(path, detail, 'POST', payload)).status, 403);
    strictEqual((await request(path, { ...auth, Origin: 'null' }, 'POST', payload)).status, 403);
    strictEqual((await request(path + '?extra=true', auth, 'POST', payload)).status, 403);
    const post = (body: object) => request(path, auth, 'POST', JSON.stringify(body));
    const before = store.dashboard();
    for (const extra of [{ action: 'unknown' }, { operation: 'stop' }, { action: null }]) {
        strictEqual(
            (await post({ ...extra, email: PILOT_EMAIL, revision: before.revision })).status,
            403,
        );
    }
    deepStrictEqual(reads, []);
    deepStrictEqual(calls, []);
    const response = await request(dashboard, detail);
    strictEqual(response.headers.get('cache-control'), 'no-store');
    deepStrictEqual(await response.json(), preview);
    deepStrictEqual(reads, [digest]);
    const mismatch = await request(dashboard, {
        ...detail,
        'X-Signature-Admin': '1;group-pf=' + 'b'.repeat(64),
    });
    strictEqual(mismatch.status, 404);
    doesNotMatch(await mismatch.text(), /Private/);
    const issued = (await (await post(start)).json()) as Dashboard;
    deepStrictEqual(issued.groupPf, summary());
    deepStrictEqual(store.dashboard(), before);
    for (const target of [{ email: PILOT_EMAIL }, { group: before.accounts[0].group }]) {
        const rejected = await post({ ...target, revision: before.revision });
        strictEqual(rejected.status, 409);
        match(await rejected.text(), /OM/);
    }
    stale = true;
    store.change(before.revision, { action: 'end' });
    const status = (await (await request(dashboard, auth)).json()) as Dashboard;
    deepStrictEqual(status.groupPf, summary());
    strictEqual((await request(dashboard, detail)).status, 404);
    strictEqual((await post(start)).status, 403);
    const stop = { ...start, operation: 'stop-group', revision: 16 };
    strictEqual((await post(stop)).status, 200);
    deepStrictEqual(calls, [start, stop]);
});

void test('a roaming digest grants no access without a valid same-origin admin GET and cannot authorize writes', async (t) => {
    const snapshot: RoamingSnapshot = {
        digest: 'c'.repeat(64),
        createdAt: '2026-12-17T11:00:00Z',
        newMessage: 'Example',
        replyAndForward: '',
        signatures: [
            {
                name: 'Example',
                preview: '<p>Private</p>',
                text: 'Private',
                formats: ['htm', 'txt'],
            },
        ],
    };
    const reads: string[] = [];
    let current = true;
    const { request, signIn, store, advance } = await fixture(
        t,
        undefined,
        {
            present: (state) => ({
                ...state,
                directory: { syncedAt: snapshot.createdAt, memberCount: 1, stale: false },
            }),
        },
        {
            list: () => new Map(),
            detail(digest) {
                reads.push(digest);
                return current ? snapshot : undefined;
            },
        },
    );
    const before = store.dashboard();
    const value = '1;roaming=' + snapshot.digest;
    const header = { 'X-Signature-Admin': value };
    const guest = await request(dashboard, header);
    strictEqual(guest.status, 401);
    doesNotMatch(await guest.text(), /Private|c{64}/);
    const Cookie = await signIn();
    const headers = { Cookie, Origin: origin, ...header };
    strictEqual((await request(dashboard, headers, 'HEAD')).status, 403);
    strictEqual((await request(dashboard + '?extra=true', headers)).status, 403);
    for (const invalid of [
        { ...headers, Origin: 'https://other.example.test' },
        { ...headers, 'Sec-Fetch-Site': 'cross-site' },
        ...[value.slice(0, -1), value + 'd', value + ';extra', '1;roaming=' + 'C'.repeat(64)].map(
            (bad) => ({ ...headers, 'X-Signature-Admin': bad }),
        ),
    ]) {
        const denied = await request(dashboard, invalid);
        strictEqual(denied.status, 403);
        doesNotMatch(await denied.text(), /Private|c{64}/);
    }
    const path = '/api/v1/accounts/' + encodeURIComponent(PILOT_EMAIL) + '/versions';
    const body = JSON.stringify({
        revision: before.revision,
        name: 'Test',
        source: 'web',
        newHtml: 'Example',
        replyHtml: null,
    });
    const write = await request(
        path,
        { ...headers, 'Content-Type': 'application/json' },
        'POST',
        body,
    );
    strictEqual(write.status, 403);
    strictEqual((await request('/auth/logout', headers, 'POST')).status, 403);
    deepStrictEqual(reads, []);
    const response = await request(dashboard, headers);
    strictEqual(response.status, 200);
    strictEqual(response.headers.get('cache-control'), 'no-store');
    deepStrictEqual(await response.json(), snapshot);
    const changed = 'd'.repeat(64);
    const mismatch = await request(dashboard, {
        ...headers,
        'X-Signature-Admin': '1;roaming=' + changed,
    });
    strictEqual(mismatch.status, 404);
    doesNotMatch(await mismatch.text(), /Private|c{64}/);
    current = false;
    const gone = await request(dashboard, headers);
    strictEqual(gone.status, 404);
    doesNotMatch(await gone.text(), /Private|c{64}/);
    advance(1_800_000);
    strictEqual((await request(dashboard, headers)).status, 401);
    deepStrictEqual(reads, [snapshot.digest, changed, snapshot.digest]);
    deepStrictEqual(store.dashboard(), before);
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
