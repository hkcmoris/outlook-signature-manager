import { deepStrictEqual, match, ok, strictEqual, throws } from 'node:assert/strict';
import { createHash, generateKeyPairSync, sign } from 'node:crypto';
import { mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { test, type TestContext } from 'node:test';
import { jwtVerify, SignJWT, type JWTPayload } from 'jose';

import { adminIdentity } from '../src/admin/entra.js';

const tenant = '10000000-0000-4000-8000-000000000001';
const client = '20000000-0000-4000-8000-000000000002';
const admin = '30000000-0000-4000-8000-000000000003';
const authority = `https://login.microsoftonline.com/${tenant}`;
const callback = 'https://outlook.hgmann.local/auth/callback';
const verifier = 'x'.repeat(43);
const challenge = createHash('sha256').update(verifier).digest('base64url');
const application = generateKeyPairSync('rsa', { modulusLength: 2048 });
const microsoft = generateKeyPairSync('rsa', { modulusLength: 2048 });

// Build a temporary X.509 v1 certificate using only Node, including on Windows without openssl.exe.
function certificate(): Buffer {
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
        application.publicKey.export({ type: 'spki', format: 'der' }),
    );
    const signature = sign('sha256', body, application.privateKey);
    return sequence(body, algorithm, Buffer.from([3, 0x82, 1, 1, 0]), signature);
}

function configure(t: TestContext) {
    const dir = mkdtempSync(join(tmpdir(), 'entra-test-'));
    const options = {
        ADMIN_TENANT_ID: tenant,
        ADMIN_CLIENT_ID: client,
        ADMIN_OID: admin,
        ADMIN_CERT_PATH: join(dir, 'test.cer'),
        ADMIN_KEY_PATH: join(dir, 'test.pem'),
    };
    const previous = { ...process.env };
    t.after(() => {
        for (const name of Object.keys(options)) {
            if (previous[name] === undefined) delete process.env[name];
            else process.env[name] = previous[name];
        }
        rmSync(dir, { recursive: true, force: true });
    });
    Object.assign(process.env, options);
    const cert = certificate();
    writeFileSync(options.ADMIN_CERT_PATH, cert);
    writeFileSync(
        options.ADMIN_KEY_PATH,
        application.privateKey.export({ type: 'pkcs8', format: 'pem' }),
        { mode: 0o600 },
    );
    return { cert, options };
}

function issue(overrides: JWTPayload = {}, key = microsoft.privateKey): Promise<string> {
    const now = Math.floor(Date.now() / 1000);
    return new SignJWT({
        iss: authority + '/v2.0',
        aud: client,
        ver: '2.0',
        tid: tenant,
        oid: admin,
        iat: now,
        nbf: now - 1,
        exp: now + 300,
        nonce: 'one-use',
        sub: 'account',
        ...overrides,
    })
        .setProtectedHeader({ alg: 'RS256', kid: 'test-key' })
        .sign(key);
}

function mockEntra(t: TestContext) {
    const requests: Request[] = [];
    const service = {
        respond: (): Promise<Response> => issue().then((id_token) => Response.json({ id_token })),
    };
    const stub: typeof fetch = (url, init) => {
        const request = new Request(url, init);
        requests.push(request);
        if (request.url === authority + '/discovery/v2.0/keys') {
            const jwk = microsoft.publicKey.export({ format: 'jwk' });
            return Promise.resolve(Response.json({ keys: [{ ...jwk, kid: 'test-key' }] }));
        }
        return service.respond();
    };
    t.mock.method(globalThis, 'fetch', stub);
    return { requests, service };
}

void test('admin authorization redirects to tenant v2, exchanges PKCE and authenticates with a fresh certificate assertion', async (t) => {
    const { cert } = configure(t);
    const { requests } = mockEntra(t);
    const identity = adminIdentity();
    const url = new URL(identity.authorize('state&value', 'one-use', challenge));
    strictEqual(url.origin + url.pathname, authority + '/oauth2/v2.0/authorize');
    deepStrictEqual(Object.fromEntries(url.searchParams), {
        client_id: client,
        redirect_uri: callback,
        scope: 'openid profile',
        response_type: 'code',
        response_mode: 'query',
        prompt: 'select_account',
        state: 'state&value',
        nonce: 'one-use',
        code_challenge_method: 'S256',
        code_challenge: challenge,
    });
    const ids = new Set<string>();
    for (const code of ['a+b&=', 'next']) {
        strictEqual(await identity.redeem(code, verifier, 'one-use'), true);
        const request = requests.at(code === 'next' ? -1 : 0)!;
        strictEqual(request.url, authority + '/oauth2/v2.0/token');
        strictEqual(request.method, 'POST');
        strictEqual(request.redirect, 'error');
        match(request.headers.get('content-type')!, /^application\/x-www-form-urlencoded/);
        const { client_assertion, ...fields } = Object.fromEntries(
            new URLSearchParams(await request.text()),
        );
        deepStrictEqual(fields, {
            client_id: client,
            redirect_uri: callback,
            scope: 'openid profile',
            grant_type: 'authorization_code',
            code,
            code_verifier: verifier,
            client_assertion_type: 'urn:ietf:params:oauth:client-assertion-type:jwt-bearer',
        });
        const { payload, protectedHeader } = await jwtVerify(
            client_assertion,
            application.publicKey,
            {
                algorithms: ['PS256'],
                audience: request.url,
                issuer: client,
                subject: client,
            },
        );
        strictEqual(protectedHeader.typ, 'JWT');
        strictEqual(
            protectedHeader['x5t#S256'],
            createHash('sha256').update(cert).digest('base64url'),
        );
        strictEqual(payload.nbf, payload.iat);
        strictEqual(payload.exp! - payload.iat!, 300);
        ok(payload.jti);
        ids.add(payload.jti);
    }
    strictEqual(ids.size, 2);
    strictEqual(requests.length, 3);
    strictEqual(requests[1].method, 'GET');
    strictEqual(requests[1].url, authority + '/discovery/v2.0/keys');
});

void test('admin identity rejects unsigned or substituted claims, even with the expected email address', async (t) => {
    configure(t);
    const { service } = mockEntra(t);
    const identity = adminIdentity();
    for (const overrides of [
        { oid: client, email: 'admin@hagemann.cz', preferred_username: 'admin@hagemann.cz' },
        { oid: undefined },
        { tid: admin },
        { iss: 'https://example.test/v2.0' },
        { aud: tenant },
        { aud: [client, tenant] },
        { nonce: 'different' },
        { nonce: undefined },
        { ver: '1.0' },
        { exp: 1 },
        { exp: undefined },
        { nbf: Math.floor(Date.now() / 1000) + 3600 },
    ]) {
        const token = await issue(overrides);
        service.respond = () => Promise.resolve(Response.json({ id_token: token }));
        strictEqual(await identity.redeem('code', verifier, 'one-use'), false);
    }
    const forged = await issue({}, application.privateKey);
    service.respond = () => Promise.resolve(Response.json({ id_token: forged }));
    strictEqual(await identity.redeem('code', verifier, 'one-use'), false);
    const unsigned =
        Buffer.from('{"alg":"none"}').toString('base64url') + '.' + forged.split('.')[1] + '.';
    service.respond = () => Promise.resolve(Response.json({ id_token: unsigned }));
    strictEqual(await identity.redeem('code', verifier, 'one-use'), false);
});

void test('missing inputs, unexpected token responses and provider errors deny access', async (t) => {
    configure(t);
    const { requests, service } = mockEntra(t);
    const identity = adminIdentity();
    strictEqual(await identity.redeem('', verifier, 'one-use'), false);
    strictEqual(await identity.redeem('code', '', 'one-use'), false);
    strictEqual(await identity.redeem('code', verifier, ''), false);
    strictEqual(requests.length, 0);
    for (const response of [
        Response.json({ id_token: await issue() }, { status: 400 }),
        Response.json({ access_token: await issue() }),
        Response.json({ id_token: 'broken' }),
        new Response('invalid json'),
    ]) {
        service.respond = () => Promise.resolve(response);
        strictEqual(await identity.redeem('code', verifier, 'one-use'), false);
    }
    service.respond = () => Promise.reject(new Error('offline'));
    strictEqual(await identity.redeem('code', verifier, 'one-use'), false);
});

void test('admin startup rejects missing or invalid IDs and mismatched credentials', (t) => {
    const { options } = configure(t);
    delete process.env.ADMIN_OID;
    throws(adminIdentity, /ADMIN_OID/);
    process.env.ADMIN_OID = 'admin@hagemann.cz';
    throws(adminIdentity, /ADMIN_OID/);
    process.env.ADMIN_OID = admin;
    writeFileSync(
        options.ADMIN_KEY_PATH,
        microsoft.privateKey.export({ type: 'pkcs8', format: 'pem' }),
    );
    throws(adminIdentity, /matching RSA/);
});
