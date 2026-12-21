import { deepStrictEqual, strictEqual, throws } from 'node:assert/strict';
import { once } from 'node:events';
import { mkdirSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { test, type TestContext } from 'node:test';
import { generateKeyPair, SignJWT, type JWTPayload } from 'jose';
import {
    FORMS_EMAIL,
    LUCIE_EMAIL,
    PF_END,
    PF_HTML,
    PILOT_EMAIL,
    type Dashboard,
} from '@outlook-signature-manager/shared';
import { createApp } from '../src/app.js';
import { createHandler, type ComposeItem } from '../src/addin/handler.js';
import { getBooleanEnv } from '../src/config/env.js';
import { groupId, MailboxDirectory } from '../src/signatures/directory.js';
import { pilotAuthenticator, type Authenticate } from '../src/signatures/identity.js';
import { lucieTrial, trialStatus } from '../src/roaming/archive.js';
import { ConsentRequired } from '../src/roaming/obo.js';
import { groupSync, roamingSync } from '../src/roaming/sync.js';
import { SignatureStore } from '../src/signatures/store.js';

const admin = { 'X-Signature-Admin': '1', 'Content-Type': 'application/json' };
const email = PILOT_EMAIL;
const accountPath = '/accounts/' + encodeURIComponent(email) + '/versions';
const sample = { name: 'OM', source: 'web', newHtml: '<p>New</p>', replyHtml: '<b>Reply</b>' };

async function serve(
    t: TestContext,
    store: SignatureStore,
    auth?: Authenticate,
    assets?: string,
    directory?: Pick<MailboxDirectory, 'record'>,
    onAuto?: (token: string, oid: string) => void,
    trial?: (token: string, oid: string) => void | Promise<void>,
    group?: ReturnType<typeof groupSync>,
    ownsPilot?: () => boolean,
) {
    const server = createApp(
        store,
        auth,
        assets,
        directory,
        group ? { group, ownsPilot } : onAuto ? { pilot: onAuto, trial } : undefined,
    ).listen(0, '127.0.0.1');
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
    for (const name of [
        'ADDIN_ONLY',
        'ROAMING_GROUP_ENABLED',
        'PF_EXCHANGE_CLEARED',
        'ADMIN_FORMS_PILOT',
        'PF_FORMS_EXCHANGE_CLEARED',
    ]) {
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
        (token) => Promise.resolve(token === 'test' ? 'pilot' : false),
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

async function officeTokens() {
    const tid = '00000000-0000-4000-8000-000000000001';
    const aud = '00000000-0000-4000-8000-000000000002';
    const oid = '00000000-0000-4000-8000-000000000003';
    const probeId = '00000000-0000-4000-8000-000000000004';
    const employeeId = '00000000-0000-4000-8000-000000000005';
    const keys = await generateKeyPair('RS256');
    const resolver = () => Promise.resolve(keys.publicKey);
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
    return { tid, aud, oid, probeId, employeeId, sign, resolver };
}

void test('Entra validation binds the delegated Office token to one tenant, API and pilot object', async () => {
    const { tid, aud, oid, probeId, employeeId, sign, resolver } = await officeTokens();
    const auth = pilotAuthenticator(tid, aud, oid, resolver)!;
    strictEqual(await auth(await sign({})), 'pilot');
    throws(() => pilotAuthenticator(tid, aud, oid, resolver, oid), /distinct/);
    throws(() => pilotAuthenticator(tid, aud, oid, resolver, 'invalid'), /GUID/);
    const withProbe = pilotAuthenticator(tid, aud, oid, resolver, probeId)!;
    const probeToken = await sign({ oid: probeId, preferred_username: email });
    strictEqual(await auth(probeToken), false);
    strictEqual(await withProbe(probeToken), 'probe');
    strictEqual(await withProbe(await sign({})), 'pilot');
    const observed: string[] = [];
    const observe = (value: string) => observed.push(value);
    const regular = await sign({ oid: employeeId, preferred_username: email });
    strictEqual(await withProbe(regular, observe), false);
    strictEqual(await withProbe(probeToken, observe), 'probe');
    strictEqual(await withProbe(await sign({}), observe), 'pilot');
    deepStrictEqual(observed, [employeeId, probeId, oid]);
    observed.length = 0;
    const notPilot = await sign({ oid: aud, preferred_username: email });
    strictEqual(await auth(notPilot), false);
    strictEqual(await withProbe(notPilot), false);
    for (const invalid of [
        { oid: undefined },
        { oid: 42 },
        { oid: 'invalid' },
        { tid: aud },
        { aud: oid },
        { iss: 'https://example.test' },
        { azp: oid },
        { exp: 1 },
        { scp: 'no_access_as_user' },
        { ver: '1.0' },
    ]) {
        strictEqual(await auth(await sign(invalid), observe), false);
        strictEqual(await withProbe(await sign({ oid: probeId, ...invalid }), observe), false);
    }
    const forged = await sign({}, (await generateKeyPair('RS256')).privateKey);
    strictEqual(await auth(forged, observe), false);
    deepStrictEqual(observed, []);
});

void test('only an exact automatic pilot launch starts a background read, independently of the directory', async (t) => {
    const { tid, aud, oid, probeId, employeeId, sign, resolver } = await officeTokens();
    const dir = mkdtempSync(join(tmpdir(), 'signature-auto-'));
    const path = join(dir, 'pilot.sqlite');
    const initial = new SignatureStore('pilot', path);
    const pending = initial.change(0, {
        action: 'import',
        email,
        input: { ...sample, source: 'web' },
    });
    initial.change(1, { action: 'verify', email, version: pending.accounts[0].versions[0].id });
    initial.close();
    const store = new SignatureStore('pilot', path, false, undefined, true);
    const verify = pilotAuthenticator(tid, aud, oid, resolver, probeId)!;
    const auth: Authenticate = (token, observe) =>
        token === 'no-oid' ? Promise.resolve('pilot') : verify(token, observe);
    const calls: [string, string][] = [];
    const onAuto = (token: string, verified: string) => {
        calls.push([token, verified]);
        throw new Error('private');
    };
    const { base } = await serve(t, store, auth, undefined, undefined, onAuto);
    t.after(() => rmSync(dir, { recursive: true, force: true }));
    const owner = await sign({});
    const query = 'mode=new&launch=auto&sender=' + email;
    const get = (params: string, token = owner, method = 'GET') =>
        fetch(base + '/signature?' + params, {
            method,
            headers: { Authorization: 'Bearer ' + token },
        });
    for (const other of [
        'no-oid',
        'invalid',
        await sign({ oid: probeId }),
        await sign({ oid: employeeId, preferred_username: email }),
        await sign({ tid: aud }),
    ])
        await get(query, other);
    await get(query, owner, 'HEAD');
    for (const params of [
        query.replace(email, FORMS_EMAIL),
        query.replace('new', 'activity'),
        query.replace('new', 'unknown'),
        query.replace('auto', 'manual'),
        query.replace('launch=auto&', ''),
        query + '&extra=value',
        query + '&launch=auto',
        query + '&event=applied-new',
        'event=applied-new',
        'event=applied-reply',
    ])
        await get(params);
    const local = await serve(
        t,
        new SignatureStore('pilot', ':memory:'),
        auth,
        undefined,
        undefined,
        onAuto,
    );
    await fetch(local.base + '/signature?' + query, {
        headers: { Authorization: 'Bearer ' + owner },
    });
    strictEqual(calls.length, 0);

    deepStrictEqual(await (await get(query)).json(), { html: sample.newHtml });
    const reply = await get(query.replace('new', 'reply').replace(email, email.toUpperCase()));
    deepStrictEqual(await reply.json(), { html: sample.replyHtml });
    deepStrictEqual(calls, [
        [owner, oid],
        [owner, oid],
    ]);
});

void test('group reads only automatic self launches and never returns cloud content to the add-in', async (t) => {
    const { tid, aud, oid, probeId, employeeId, sign, resolver } = await officeTokens();
    const dir = mkdtempSync(join(tmpdir(), 'roaming-group-api-'));
    mkdirSync(join(dir, 'activity'));
    const member = 'member@hagemann.sk';
    writeFileSync(
        join(dir, 'roster.json'),
        JSON.stringify({
            groupId,
            syncedAt: new Date().toISOString(),
            memberCount: 2,
            members: [
                { oid, email: PILOT_EMAIL, name: 'Owner', inGroup: true },
                { oid: probeId, email: FORMS_EMAIL, name: 'Forms', inGroup: false },
                { oid: employeeId, email: member, name: 'Member', inGroup: true },
            ],
        }),
    );
    const path = join(dir, 'pilot.sqlite');
    new SignatureStore('pilot', path).close();
    const store = new SignatureStore('pilot', path, false, undefined, true);
    const writer = new MailboxDirectory(dir, 'writer');
    const calls: string[] = [];
    const tokens: string[] = [];
    const task = groupSync(
        dir,
        dir,
        (token) => {
            tokens.push(token);
            return Promise.resolve('delegated');
        },
        (address) => {
            calls.push(address);
            return Promise.resolve({
                newMessage: 'Cloud',
                replyAndForward: '',
                signatures: [{ name: 'Cloud', html: '<b>Private</b>', text: 'Private' }],
            });
        },
    );
    const { base } = await serve(
        t,
        store,
        pilotAuthenticator(tid, aud, oid, resolver, probeId),
        undefined,
        writer,
        undefined,
        undefined,
        task,
    );
    t.after(() => {
        writer.close();
        rmSync(dir, { recursive: true, force: true });
    });
    const owner = await sign({});
    const employee = await sign({ oid: employeeId });
    const probe = await sign({ oid: probeId });
    const get = async (
        token: string,
        sender: string,
        mode = 'activity',
        launch = 'auto',
        method = 'GET',
    ) =>
        fetch(
            base +
                '/signature?sender=' +
                encodeURIComponent(sender) +
                '&mode=' +
                mode +
                '&launch=' +
                launch,
            { method, headers: { Authorization: 'Bearer ' + token } },
        );
    await get('invalid', member);
    await get(employee, member, 'activity', 'manual');
    await get(employee, member, 'activity', 'auto&extra=1');
    await get(employee, member, 'activity', 'auto', 'HEAD');
    await get(employee, PILOT_EMAIL);
    await get(owner, member);
    await get(probe, FORMS_EMAIL, 'reply');
    await get(await sign({ oid: aud }), member);
    deepStrictEqual(tokens, []);
    for (const response of [await get(employee, member), await get(owner, PILOT_EMAIL, 'new')]) {
        strictEqual(response.status, 204);
        strictEqual(await response.text(), '');
    }
    deepStrictEqual(tokens, [employee, owner]);
    deepStrictEqual(calls, [member, PILOT_EMAIL]);
});

void test('pilot migration suppresses the local signature after authentication but preserves automatic imports', async (t) => {
    const dir = mkdtempSync(join(tmpdir(), 'roaming-migration-'));
    const path = join(dir, 'pilot.sqlite');
    let now = new Date('2026-12-17');
    const initial = new SignatureStore('pilot', path, true, () => now);
    const pending = initial.change(0, {
        action: 'import',
        email,
        input: { ...sample, source: 'web' },
    });
    initial.change(1, { action: 'verify', email, version: pending.accounts[0].versions[0].id });
    initial.change(2, { action: 'assign', target: { email } });
    initial.close();
    const store = new SignatureStore('pilot', path, true, () => now, true);
    let migrated = false;
    const imports: string[][] = [];
    const { base } = await serve(
        t,
        store,
        (token, observe) => {
            if (token !== 'owner') return Promise.resolve(false);
            observe?.('verified');
            return Promise.resolve('pilot');
        },
        undefined,
        { record: () => undefined },
        undefined,
        undefined,
        (token, oid, address) => {
            imports.push([token, oid, address]);
            return Promise.resolve();
        },
        () => migrated,
    );
    t.after(() => rmSync(dir, { recursive: true, force: true }));
    const get = (mode: string, launch: string, token = 'owner') =>
        fetch(
            base +
                '/signature?sender=' +
                encodeURIComponent(email) +
                '&mode=' +
                mode +
                '&launch=' +
                launch,
            { headers: { Authorization: 'Bearer ' + token } },
        );
    strictEqual((await get('new', 'manual')).status, 200);
    migrated = true;
    strictEqual((await get('new', 'auto', 'invalid')).status, 401);
    strictEqual((await get('invalid', 'auto')).status, 400);
    strictEqual((await get('new', 'manual')).status, 204);
    strictEqual((await get('reply', 'auto')).status, 204);
    now = new Date(PF_END);
    strictEqual(store.signature(email, 'new'), sample.newHtml);
    strictEqual((await get('new', 'auto')).status, 204);
    deepStrictEqual(imports, [
        ['owner', 'verified', email],
        ['owner', 'verified', email],
    ]);
});

void test('one automatic self launch can try the consent-free read, never a delegate or manual request', async (t) => {
    const { tid, aud, oid, probeId, employeeId, sign, resolver } = await officeTokens();
    const dir = mkdtempSync(join(tmpdir(), 'lucie-trial-'));
    mkdirSync(join(dir, 'activity'));
    const now = Date.now();
    const until = now + 60_000;
    const env = {
        SIGNATURE_DIRECTORY: dir,
        ADDIN_PILOT_OID: oid,
        ADDIN_PROBE_OID: probeId,
        ROAMING_LUCIE_OID: employeeId,
        ROAMING_LUCIE_UNTIL: new Date(until).toISOString(),
    };
    const archive = lucieTrial(dir, env)!;
    strictEqual(lucieTrial(dir, { ...env, ROAMING_LUCIE_UNTIL: '' }), undefined);
    strictEqual(lucieTrial(dir, { ...env, ROAMING_LUCIE_OID: oid }), undefined);
    const roster = (member = employeeId, at = now) =>
        writeFileSync(
            join(dir, 'roster.json'),
            JSON.stringify({
                groupId,
                syncedAt: new Date(at).toISOString(),
                memberCount: 1,
                members: [
                    { email: PILOT_EMAIL, oid, name: 'Pilot' },
                    { email: FORMS_EMAIL, oid: probeId, name: 'Forms' },
                    { email: LUCIE_EMAIL, oid: member, name: 'Trial' },
                ],
            }),
        );
    const path = join(dir, 'pilot.sqlite');
    new SignatureStore('pilot', path).close();
    const store = new SignatureStore('pilot', path, false, undefined, true);
    const writer = new MailboxDirectory(dir, 'writer');
    const auth = pilotAuthenticator(tid, aud, oid, resolver, probeId)!;
    const attempts: string[] = [];
    let reads = 0;
    const trial = () =>
        roamingSync(
            archive,
            (value) => {
                attempts.push(value);
                throw new ConsentRequired('AADSTS65001');
            },
            () => {
                reads++;
                throw new Error('must not fetch');
            },
            () => now,
        );
    const { base } = await serve(
        t,
        store,
        auth,
        undefined,
        writer,
        () => {
            throw new Error('pilot');
        },
        trial(),
    );
    t.after(() => {
        writer.close();
        rmSync(dir, { recursive: true, force: true });
    });
    const token = await sign({ oid: employeeId });
    const query = 'mode=activity&sender=' + LUCIE_EMAIL + '&launch=auto';
    const get = async (bearer = token, q = query, method = 'GET') =>
        fetch(base + '/signature?' + q, { method, headers: { Authorization: 'Bearer ' + bearer } });
    roster(aud);
    await get();
    roster(employeeId, now - 91 * 60_000);
    await get();
    roster();
    strictEqual(trialStatus(archive, until), undefined);
    for (const other of [
        await sign({}),
        await sign({ oid: probeId }),
        await sign({ oid: aud }),
        'invalid',
    ])
        await get(other);
    for (const wrong of [
        query.replace('auto', 'manual'),
        query.replace(LUCIE_EMAIL, PILOT_EMAIL),
        query.replace('activity', 'new'),
        query + '&extra=1',
    ])
        await get(token, wrong);
    await get(token, query, 'HEAD');
    deepStrictEqual(attempts, []);
    strictEqual(trialStatus(archive, now)?.state, 'waiting');
    const response = await get();
    strictEqual(response.status, 204);
    strictEqual(await response.text(), '');
    await get();
    await trial()(token, employeeId);
    strictEqual(reads, 0);
    deepStrictEqual(attempts, [token]);
    strictEqual(trialStatus(archive, until)?.state, 'consent');
    strictEqual(trialStatus(archive, until)?.snapshot, null);
    roster(aud);
    strictEqual(trialStatus(archive, now), undefined);
});

void test('signed activity launches update only the verified member and never expose a signature or administration', async (t) => {
    const { tid, aud, oid, probeId, employeeId, sign, resolver } = await officeTokens();
    const dir = mkdtempSync(join(tmpdir(), 'signature-activity-'));
    const path = join(dir, 'pilot.sqlite');
    const syncedAt = '2026-12-16T15:00:00.000Z';
    const clock = () => new Date(syncedAt);
    const employee = 'member@hagemann.sk';
    mkdirSync(join(dir, 'activity'));
    writeFileSync(
        join(dir, 'roster.json'),
        JSON.stringify({
            groupId,
            syncedAt,
            memberCount: 2,
            members: [
                { oid, email, name: 'Pilot' },
                { oid: probeId, email: FORMS_EMAIL, name: 'Forms' },
                { oid: employeeId, email: employee, name: 'Member' },
            ],
        }),
    );
    const db = new SignatureStore('pilot', path, true, clock);
    const pending = db.change(0, { action: 'import', email, input: { ...sample, source: 'web' } });
    db.change(1, { action: 'verify', email, version: pending.accounts[0].versions[0].id });
    db.registerEmptyForms();
    db.close();
    const saved = readFileSync(path);
    const store = new SignatureStore('pilot', path, true, clock, true);
    const writer = new MailboxDirectory(dir, 'writer', () => Date.parse(syncedAt));
    const reader = new MailboxDirectory(dir, 'reader', () => Date.parse(syncedAt));
    const auth = pilotAuthenticator(tid, aud, oid, resolver, probeId)!;
    const { base } = await serve(t, store, auth, undefined, writer);
    t.after(() => {
        writer.close();
        reader.close();
        rmSync(dir, { recursive: true, force: true });
    });
    const activity = () => reader.present(store.dashboard()).accounts.map((a) => a.activity);
    const blank = { automaticAt: null, manualAt: null };
    const owner = await sign({});
    const forms = await sign({ oid: probeId });
    const regular = await sign({ oid: employeeId, preferred_username: email });
    const get = (token: string, query: string, method = 'GET') =>
        fetch(base + '/signature?' + query, {
            method,
            headers: { Authorization: 'Bearer ' + token },
        });
    const query = 'mode=activity&launch=auto&sender=' + employee;
    strictEqual((await fetch(base + '/signature?' + query, { headers: admin })).status, 401);
    strictEqual((await get(await sign({ oid: employeeId, tid: aud }), query)).status, 401);
    strictEqual((await get('bad-token', query)).status, 401);
    strictEqual((await get(regular, query, 'HEAD')).status, 400);
    strictEqual((await get(regular, query, 'POST')).status, 404);
    for (const malformed of [
        query + '&sender=' + email,
        query + '&launch=manual',
        query + '&event=applied-new',
        query.replace('auto', 'unknown'),
        query.replace('launch=auto&', ''),
        'mode=activity&launch=auto',
    ])
        strictEqual((await get(regular, malformed)).status, 400);
    for (const other of [owner, forms, await sign({ oid: aud })]) {
        strictEqual((await get(other, query)).status, 204);
    }
    for (const target of [email, FORMS_EMAIL]) {
        const spoofed = query.replace(employee, target);
        strictEqual((await get(regular, spoofed)).status, 204);
        strictEqual((await get(regular, spoofed.replace('activity', 'new'))).status, 401);
    }
    for (const mode of ['new', 'reply']) {
        strictEqual((await get(regular, query.replace('activity', mode))).status, 401);
    }
    strictEqual((await get(regular, 'event=applied-new')).status, 401);
    const headers = { ...admin, Authorization: 'Bearer ' + regular };
    strictEqual((await fetch(base + '/dashboard', { headers })).status, 404);
    deepStrictEqual(activity(), [blank, blank, blank]);

    const auto = await get(regular, query.replace(employee, employee.toUpperCase()));
    strictEqual(auto.status, 204);
    strictEqual(await auto.text(), '');
    strictEqual(auto.headers.get('cache-control'), 'no-store');
    strictEqual(auto.headers.has('x-hagemann-probe'), false);
    deepStrictEqual(activity(), [blank, blank, { automaticAt: syncedAt, manualAt: null }]);
    strictEqual((await get(regular, query.replace('auto', 'manual'))).status, 204);
    const personal = await get(owner, 'mode=new&launch=auto&sender=' + email);
    deepStrictEqual(await personal.json(), { html: sample.newHtml });
    const probe = await get(forms, 'mode=reply&launch=manual&sender=' + FORMS_EMAIL);
    strictEqual(probe.status, 204);
    strictEqual(probe.headers.get('x-hagemann-probe'), 'manual');
    deepStrictEqual(activity(), [
        { automaticAt: syncedAt, manualAt: null },
        { automaticAt: null, manualAt: syncedAt },
        { automaticAt: syncedAt, manualAt: syncedAt },
    ]);
    deepStrictEqual(readFileSync(path), saved);
});

void test('only the forms identity and matching sender can report a launch without accessing any signature', async (t) => {
    const dir = mkdtempSync(join(tmpdir(), 'signature-probe-'));
    const path = join(dir, 'pilot.sqlite');
    const db = new SignatureStore('pilot', path, true);
    const pending = db.change(0, { action: 'import', email, input: { ...sample, source: 'web' } });
    db.change(1, { action: 'verify', email, version: pending.accounts[0].versions[0].id });
    db.close();
    const saved = readFileSync(path);
    const reader = new SignatureStore('pilot', path, true, undefined, true);
    const { base } = await serve(t, reader, (token) =>
        Promise.resolve(token === 'forms' ? 'probe' : token === 'owner' ? 'pilot' : false),
    );
    t.after(() => rmSync(dir, { recursive: true, force: true }));
    const forms = 'formulare%40hagemann.cz';
    const fetchAs = (token: string, query: string, method = 'GET') =>
        fetch(base + '/signature?' + query, {
            method,
            headers: { Authorization: 'Bearer ' + token },
        });
    const query = 'sender=' + forms + '&mode=new&launch=auto';
    for (const launch of ['auto', 'manual']) {
        const reply = await fetchAs('forms', 'sender=' + forms + '&mode=reply&launch=' + launch);
        strictEqual(reply.status, 204);
        strictEqual(reply.headers.get('X-Hagemann-Probe'), launch);
        strictEqual(await reply.text(), '');
    }
    for (const res of [
        await fetchAs('owner', query),
        await fetchAs('forms', query.replace(forms, email)),
        await fetchAs('forms', query, 'HEAD'),
        await fetchAs('forms', query + '&launch=manual'),
        await fetchAs('forms', query.replace('new', 'bogus')),
        await fetchAs('forms', 'sender=' + forms + '&mode=new'),
    ]) {
        strictEqual(res.status, 204);
        strictEqual(res.headers.has('X-Hagemann-Probe'), false);
    }
    strictEqual((await fetchAs('forms', 'event=applied-new')).status, 401);
    strictEqual((await fetchAs('unknown', query)).status, 401);
    const personal = await fetchAs('owner', query.replace(forms, email));
    strictEqual(personal.status, 200);
    strictEqual(personal.headers.has('X-Hagemann-Probe'), false);
    deepStrictEqual(readFileSync(path), saved);
});

void test('an assigned forms mailbox serves only PF to its own Office session and stops exactly at expiry', async (t) => {
    const dir = mkdtempSync(join(tmpdir(), 'signature-forms-'));
    const path = join(dir, 'pilot.sqlite');
    let now = Date.parse(PF_END) - 1;
    const clock = () => new Date(now);
    const adminStore = new SignatureStore('pilot', path, true, clock, false, true);
    adminStore.registerEmptyForms();
    adminStore.change(adminStore.dashboard().revision, {
        action: 'assign',
        target: { email: FORMS_EMAIL },
    });
    adminStore.close();
    const read = new SignatureStore('pilot', path, true, clock, true, true);
    const { base } = await serve(t, read, (token) =>
        Promise.resolve(token === 'forms' ? 'probe' : token === 'owner' ? 'pilot' : false),
    );
    t.after(() => rmSync(dir, { recursive: true, force: true }));
    const query = (sender: string, mode: string, launch: string) =>
        new URLSearchParams({ sender, mode, launch }).toString();
    const get = (q: string, token = 'forms') =>
        fetch(base + '/signature?' + q, { headers: { Authorization: 'Bearer ' + token } });
    for (const mode of ['new', 'reply']) {
        for (const launch of ['auto', 'manual']) {
            const q = query(FORMS_EMAIL, mode, launch);
            const response = await get(q);
            strictEqual(response.status, 200);
            deepStrictEqual(await response.json(), { html: PF_HTML });
            strictEqual(response.headers.get('x-hagemann-probe'), launch);
            strictEqual((await get(q, 'owner')).status, 204);
            strictEqual((await get(q + '&launch=auto')).status, 204);
            strictEqual((await get(query(PILOT_EMAIL, mode, launch))).status, 204);
        }
        strictEqual((await get('event=applied-' + mode)).status, 204);
    }
    now++;
    for (const mode of ['new', 'reply']) {
        strictEqual((await get(query(FORMS_EMAIL, mode, 'auto'))).status, 204);
    }
});

void test('Office event through HTTP serves only verified pilot, once per compose, re-evaluates the deadline and does not rewrite a saved draft', async (t) => {
    let now = new Date('2027-01-09T22:59:59Z');
    const store = new SignatureStore('pilot', ':memory:', true, () => now);
    const { base, post, origin } = await serve(t, store, (token) =>
        Promise.resolve(token === 'local-test' ? 'pilot' : false),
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
