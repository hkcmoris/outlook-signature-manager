import { deepStrictEqual, match, ok, rejects, strictEqual, throws } from 'node:assert/strict';
import { createHash, generateKeyPairSync, sign } from 'node:crypto';
import { mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { test, type TestContext } from 'node:test';
import { jwtVerify } from 'jose';

import {
    ConsentRequired,
    createCampaignExchange,
    createExchange,
    createLucieReader,
    createTrialExchange,
} from '../src/roaming/obo.js';

const tenant = '10000000-0000-4000-8000-000000000001';
const client = '20000000-0000-4000-8000-000000000002';
const scope = 'https://outlook.office.com/MailboxSettings.Read';
const success = { token_type: 'Bearer', scope, access_token: 'opaque-outlook-token' };
const application = generateKeyPairSync('rsa', { modulusLength: 2048 });

// Generate a temporary X.509 v1 certificate without requiring openssl.exe on Windows.
function certificate(keys = application): Buffer {
    function sequence(...parts: Buffer[]): Buffer {
        const content = Buffer.concat(parts);
        const header = Buffer.from([0x30, 0x82, content.length >> 8, content.length & 255]);
        return Buffer.concat([header, content]);
    }
    const algorithm = Buffer.from('300d06092a864886f70d01010b0500', 'hex'); // sha256WithRSAEncryption
    const name = Buffer.from('300f310d300b06035504030c0454657374', 'hex'); // CN=Test
    const body = sequence(
        Buffer.from([2, 1, 1]),
        algorithm,
        name,
        Buffer.from('0\x1e\x17\x0d200101000000Z\x17\x0d490101000000Z', 'ascii'),
        name,
        keys.publicKey.export({ type: 'spki', format: 'der' }),
    );
    const signature = sign('sha256', body, keys.privateKey);
    return sequence(body, algorithm, Buffer.from([3, 0x82, 1, 1, 0]), signature);
}

function configure(t: TestContext, keys = application) {
    const dir = mkdtempSync(join(tmpdir(), 'obo-test-'));
    t.after(() => rmSync(dir, { recursive: true, force: true }));
    const config = {
        tenant,
        client,
        certPath: join(dir, 'test.cer'),
        keyPath: join(dir, 'test.pem'),
    };
    const cert = certificate(keys);
    writeFileSync(config.certPath, cert);
    writeFileSync(config.keyPath, keys.privateKey.export({ type: 'pkcs8', format: 'pem' }), {
        mode: 0o600,
    });
    return { config, cert };
}

void test('OBO requests only Outlook read settings with a fresh certificate assertion for each user token', async (t) => {
    const { config, cert } = configure(t);
    const requests: Request[] = [];
    const exchange = createExchange(config, (url, init) => {
        requests.push(new Request(url, init));
        ok(init?.signal);
        return Promise.resolve(
            Response.json({
                ...success,
                scope: requests.length === 1 ? scope : 'MailboxSettings.Read',
            }),
        );
    });
    const ids = new Set<string>();
    for (const assertion of ['addin-token+1=', 'addin-token-2']) {
        strictEqual(await exchange(assertion), success.access_token);
        const req = requests.at(-1)!;
        strictEqual(req.url, `https://login.microsoftonline.com/${tenant}/oauth2/v2.0/token`);
        strictEqual(req.method, 'POST');
        strictEqual(req.redirect, 'error');
        strictEqual(req.cache, 'no-store');
        strictEqual(req.credentials, 'omit');
        strictEqual(req.headers.has('authorization'), false);
        match(req.headers.get('content-type')!, /^application\/x-www-form-urlencoded/);
        const form = new URLSearchParams(await req.text());
        strictEqual(form.size, 7);
        const { client_assertion, ...fields } = Object.fromEntries(form);
        deepStrictEqual(fields, {
            grant_type: 'urn:ietf:params:oauth:grant-type:jwt-bearer',
            client_id: client,
            client_assertion_type: 'urn:ietf:params:oauth:client-assertion-type:jwt-bearer',
            assertion,
            requested_token_use: 'on_behalf_of',
            scope,
        });
        const { payload, protectedHeader } = await jwtVerify(
            client_assertion,
            application.publicKey,
            {
                algorithms: ['PS256'],
                audience: req.url,
                issuer: client,
                subject: client,
            },
        );
        deepStrictEqual(protectedHeader, {
            alg: 'PS256',
            typ: 'JWT',
            'x5t#S256': createHash('sha256').update(cert).digest('base64url'),
        });
        strictEqual(payload.nbf, payload.iat);
        strictEqual(payload.exp! - payload.iat!, 300);
        ok(payload.jti);
        ids.add(payload.jti);
    }
    strictEqual(ids.size, 2);
    strictEqual(requests.length, 2);
});

void test('OBO rejects unconfirmed, additional or wrong grants and invalid bearer tokens', async (t) => {
    const { config } = configure(t);
    for (const change of [
        { scope: undefined },
        { scope: 'https://graph.microsoft.com/MailboxSettings.Read' },
        { scope: 'MailboxSettings.ReadWrite' },
        { scope: 'MailboxSettings.Read MailboxSettings.ReadWrite' },
        { scope: scope + ' Mail.Read' },
        { token_type: undefined },
        { token_type: 'Basic' },
        { access_token: undefined },
        { access_token: '' },
        { access_token: 'invalid\r\nheader' },
        { error: 'invalid_grant' },
    ]) {
        const exchange = createExchange(config, () =>
            Promise.resolve(Response.json({ ...success, ...change })),
        );
        await rejects(exchange('addin-token'), { message: 'Exchange OBO failed' });
    }
});

void test('the Lucie reader still asks only for read and accepts the matching combined grant', async (t) => {
    const { config } = configure(t);
    for (const granted of [
        'MailboxSettings.Read',
        'MailboxSettings.ReadWrite MailboxSettings.Read',
        'MailboxSettings.ReadWrite',
        'MailboxSettings.Read Mail.Send',
    ]) {
        const reader = createLucieReader(config, async (url, init) => {
            const form = new URLSearchParams(await new Request(url, init).text());
            strictEqual(form.get('scope'), scope);
            return Response.json({ ...success, scope: granted });
        });
        if (granted.endsWith('Settings.Read'))
            strictEqual(await reader('launch'), success.access_token);
        else await rejects(reader('launch'));
    }
});

void test('the trial requests exactly Outlook settings write access and permits only the optional read grant', async (t) => {
    const { config } = configure(t);
    const write = 'https://outlook.office.com/MailboxSettings.ReadWrite';
    for (const granted of [
        write,
        'MailboxSettings.ReadWrite',
        `${scope} ${write}`,
        'MailboxSettings.ReadWrite MailboxSettings.Read',
        `${write} MailboxSettings.Read`,
    ]) {
        const exchange = createTrialExchange(config, async (url, init) => {
            const req = new Request(url, init);
            strictEqual(req.url, `https://login.microsoftonline.com/${tenant}/oauth2/v2.0/token`);
            const form = new URLSearchParams(await req.text());
            deepStrictEqual(form.getAll('scope'), [write]);
            strictEqual(form.get('requested_token_use'), 'on_behalf_of');
            strictEqual(form.get('assertion'), 'trial-assertion');
            return Response.json({ ...success, scope: granted });
        });
        strictEqual(await exchange('trial-assertion'), success.access_token);
    }
});

void test('the trial rejects read-only, extra, malformed and other-resource grants without fallback', async (t) => {
    const { config } = configure(t);
    for (const granted of [
        undefined,
        ['MailboxSettings.ReadWrite'],
        scope,
        'MailboxSettings.Read',
        'https://outlook.office.com/.default',
        'https://graph.microsoft.com/MailboxSettings.ReadWrite',
        'MailboxSettings.ReadWrite https://graph.microsoft.com/MailboxSettings.Read',
        'MailboxSettings.ReadWrite Mail.Read',
        'MailboxSettings.ReadWrite MailboxSettings.Read Mail.Send',
        'MailboxSettings.ReadWrite MailboxSettings.ReadWrite',
        'MailboxSettings.ReadWrite\nMailboxSettings.Read',
    ]) {
        let calls = 0;
        const exchange = createTrialExchange(config, () => {
            calls++;
            return Promise.resolve(Response.json({ ...success, scope: granted }));
        });
        await rejects(exchange('trial-assertion'), { message: 'Exchange OBO failed' });
        strictEqual(calls, 1);
    }
});

void test('OBO distinguishes explicit consent errors from login and MFA and exposes only known public codes', async (t) => {
    const { config } = configure(t);
    for (const [failure, type, message] of [
        [{ error: 'interaction_required' }, Error, 'Exchange OBO failed'],
        [{ error: 'login_required' }, Error, 'Exchange OBO failed'],
        [{ error: 'invalid_grant', error_codes: [50076] }, Error, 'AADSTS50076'],
        [{ error: 'interaction_required', error_codes: [50079] }, Error, 'AADSTS50079'],
        [{ error: 'consent_required' }, ConsentRequired, 'Exchange OBO failed'],
        [{ error: 'invalid_grant', error_codes: [65001] }, ConsentRequired, 'AADSTS65001'],
        [{ error: 'access_denied', error_codes: [65004] }, ConsentRequired, 'AADSTS65004'],
        [
            { error: 'invalid_grant', suberror: 'consent_required' },
            ConsentRequired,
            'Exchange OBO failed',
        ],
        [{ error: 'invalid_client', error_codes: [700027] }, Error, 'AADSTS700027'],
        [{ error: 'invalid_scope', error_codes: ['70011 secret'] }, Error, 'Exchange OBO failed'],
        [{ error: 'unexpected', error_codes: [123456] }, Error, 'Exchange OBO failed'],
    ] as const) {
        const exchange = createExchange(config, () =>
            Promise.resolve(
                Response.json(
                    { ...failure, error_description: 'private account', claims: 'private claims' },
                    { status: 400 },
                ),
            ),
        );
        await rejects(exchange('addin-token'), (error: unknown) => {
            ok(error instanceof Error);
            strictEqual(error.constructor, type);
            strictEqual(error.message, message);
            strictEqual(error.cause, undefined);
            return true;
        });
    }
});

void test('OBO drops upstream, parser and redirect details and rejects missing assertions locally', async (t) => {
    const { config } = configure(t);
    let calls = 0;
    const exchange = createExchange(config, () => {
        if (++calls === 1) return Promise.reject(new Error('private token'));
        if (calls === 2) return Promise.resolve(new Response('private response'));
        return Promise.resolve(Response.json(success, { status: 307 }));
    });
    for (const assertion of ['', ' ', 'first', 'second', 'third']) {
        await rejects(exchange(assertion), { message: 'Exchange OBO failed' });
    }
    strictEqual(calls, 3);
});

void test('OBO requires fixed tenant and application GUIDs and a matching certificate', (t) => {
    const { config } = configure(t);
    throws(() => createExchange({ ...config, tenant: 'common' }), /GUID/);
    throws(() => createExchange({ ...config, client: 'not-an-id' }), /GUID/);
    const other = generateKeyPairSync('rsa', { modulusLength: 2048 });
    writeFileSync(config.keyPath, other.privateKey.export({ type: 'pkcs8', format: 'pem' }));
    throws(() => createExchange(config), /matching RSA/);
});

void test('campaign obtains offline access only for Outlook settings, then renews and rotates without the Office assertion', async (t) => {
    const { config } = configure(t);
    const requests: Request[] = [];
    const write = scope + 'Write';
    const exchange = createCampaignExchange(config, (url, init) => {
        requests.push(new Request(url, init));
        return Promise.resolve(
            Response.json({
                ...success,
                scope:
                    requests.length === 1
                        ? write
                        : 'offline_access MailboxSettings.Read MailboxSettings.ReadWrite',
                ...(requests.length <= 2 && { refresh_token: 'secret+' + requests.length + '=' }),
            }),
        );
    });
    const initial = await exchange.start('verified-assertion');
    deepStrictEqual(initial, { access: success.access_token, refresh: 'secret+1=' });
    const second = await exchange.renew(initial.refresh);
    deepStrictEqual(second, { access: success.access_token, refresh: 'secret+2=' });
    deepStrictEqual(await exchange.renew(second.refresh), second);
    const ids = new Set<string>();
    for (const [i, req] of requests.entries()) {
        strictEqual(req.url, `https://login.microsoftonline.com/${tenant}/oauth2/v2.0/token`);
        strictEqual(req.method, 'POST');
        strictEqual(req.redirect, 'error');
        strictEqual(req.credentials, 'omit');
        strictEqual(req.cache, 'no-store');
        const form = new URLSearchParams(await req.text());
        const { client_assertion, ...fields } = Object.fromEntries(form);
        deepStrictEqual(fields, {
            client_id: client,
            client_assertion_type: 'urn:ietf:params:oauth:client-assertion-type:jwt-bearer',
            scope: write + ' offline_access',
            ...(i === 0
                ? {
                      grant_type: 'urn:ietf:params:oauth:grant-type:jwt-bearer',
                      assertion: 'verified-assertion',
                      requested_token_use: 'on_behalf_of',
                  }
                : { grant_type: 'refresh_token', refresh_token: 'secret+' + i + '=' }),
        });
        const { payload } = await jwtVerify(client_assertion, application.publicKey, {
            algorithms: ['PS256'],
            issuer: client,
            subject: client,
            audience: req.url,
        });
        ok(payload.jti);
        ids.add(payload.jti);
    }
    strictEqual(ids.size, 3);
});

void test('campaign refuses missing tokens, malformed rotations and broader grants, redacting upstream details', async (t) => {
    const { config } = configure(t);
    const failure = { message: 'Exchange OBO failed' };
    const granted = { ...success, scope: scope + 'Write', refresh_token: 'private-refresh' };
    for (const change of [
        { scope },
        { scope: 'MailboxSettings.Read offline_access' },
        { scope: 'MailboxSettings.ReadWrite offline_access offline_access' },
        { scope: 'https://graph.microsoft.com/MailboxSettings.ReadWrite' },
        { scope: 'MailboxSettings.ReadWrite Mail.Send' },
        { access_token: '' },
        { refresh_token: '' },
        { refresh_token: null },
        { refresh_token: 'private\r\nsecret' },
        { refresh_token: 'X'.repeat(65537) },
        { error: 'invalid_grant', error_description: 'private-refresh' },
    ]) {
        const exchange = createCampaignExchange(config, () =>
            Promise.resolve(Response.json({ ...granted, ...change })),
        );
        await rejects(exchange.start('assertion'), failure);
        await rejects(exchange.renew('private'), failure);
    }
    const missing = createCampaignExchange(config, () =>
        Promise.resolve(Response.json({ ...granted, refresh_token: undefined })),
    );
    await rejects(missing.start('assertion'), failure);
    let calls = 0;
    const bad = createCampaignExchange(config, () => {
        calls++;
        return Promise.reject(new Error('private-refresh'));
    });
    await rejects(bad.renew('private-refresh'), failure);
    await rejects(bad.renew(''), failure);
    await rejects(bad.renew('a b'), failure);
    strictEqual(calls, 1);
});

void test('campaign encrypted refresh survives restart only for the same key, tenant, client and job', (t) => {
    const { config } = configure(t);
    const context = 'mailbox/backup/job';
    const value = 'private-refresh-'.repeat(250);
    const first = createCampaignExchange(config);
    const restart = createCampaignExchange(config);
    const envelope = first.seal(value, context);
    ok(!envelope.includes(value) && !envelope.includes(context));
    ok(first.seal(value, context) !== envelope);
    strictEqual(restart.unseal(envelope, context), value);
    const failure = { message: 'Exchange OBO failed' };
    throws(() => first.seal('', context), failure);
    throws(() => first.seal(value, ''), failure);
    throws(() => restart.unseal(envelope, context + '-other'), failure);
    const rotated = configure(t, generateKeyPairSync('rsa', { modulusLength: 2048 }));
    throws(() => createCampaignExchange(rotated.config).unseal(envelope, context), failure);
    for (const configChange of [{ tenant: client }, { client: tenant }]) {
        const other = createCampaignExchange({ ...config, ...configChange });
        throws(() => other.unseal(envelope, context), failure);
    }
    for (const i of [0, 1, 2, 3]) {
        const parts = envelope.split('.');
        const part = parts[i];
        parts[i] = (part[0] === 'A' ? 'B' : 'A') + part.slice(1);
        throws(() => restart.unseal(parts.join('.'), context), failure);
    }
    for (const malformed of [
        value,
        'a.b.c',
        envelope + '=',
        envelope + '.x',
        envelope.slice(0, -8),
    ]) {
        throws(() => restart.unseal(malformed, context), failure);
    }
});
