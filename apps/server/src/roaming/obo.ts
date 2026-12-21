import {
    createCipheriv,
    createDecipheriv,
    createHash,
    createPrivateKey,
    privateDecrypt,
    publicEncrypt,
    randomBytes,
    randomUUID,
    X509Certificate,
} from 'node:crypto';
import { readFileSync } from 'node:fs';
import { SignJWT } from 'jose';

const outlook = 'https://outlook.office.com/';
const read = 'MailboxSettings.Read';
const write = 'MailboxSettings.ReadWrite';
const guid = /^[\da-f]{8}-(?:[\da-f]{4}-){3}[\da-f]{12}$/i;
const failed = 'Exchange OBO failed';

export class ConsentRequired extends Error {}

function providerError(data: Record<string, unknown>): Error {
    // Whitelist public codes only. Descriptions and claims can include account or tenant data.
    const code: unknown = Array.isArray(data.error_codes) ? data.error_codes[0] : undefined;
    const consent = [65001, 65004];
    const diagnostic = [...consent, 50013, 50076, 50079, 500131, 650053, 650057, 70011, 700027];
    const message =
        typeof code === 'number' && diagnostic.includes(code) ? `AADSTS${code}` : failed;
    if (
        data.error === 'consent_required' ||
        data.suberror === 'consent_required' ||
        (typeof code === 'number' && consent.includes(code))
    ) {
        return new ConsentRequired(message);
    }
    return new Error(message);
}

export interface ExchangeConfig {
    tenant: string;
    client: string;
    certPath: string;
    keyPath: string;
}

type Exchange = (assertion: string) => Promise<string>;

export function createExchange(config: ExchangeConfig, request: typeof fetch = fetch): Exchange {
    const { issue } = exchangeFor(config, request);
    return async (assertion) => (await issue('read', assertion)).access;
}

// A read request for the pinned Lucie identity may also return the expressly
// granted write scope. Never request it, or offline access, on an ordinary read.
export function createLucieReader(config: ExchangeConfig, request: typeof fetch = fetch): Exchange {
    const { issue } = exchangeFor(config, request);
    return async (assertion) => (await issue('lucie-read', assertion)).access;
}

// The three-minute test never asks for offline access.
export function createTrialExchange(
    config: ExchangeConfig,
    request: typeof fetch = fetch,
): Exchange {
    const { issue } = exchangeFor(config, request);
    return async (assertion) => (await issue('trial', assertion)).access;
}

function matchesGrant(
    scope: unknown,
    permission: typeof read | typeof write,
    offline: boolean,
    lucieReader: boolean,
): boolean {
    if (typeof scope !== 'string') return false;
    const grants = scope.split(' ');
    // The token response can omit offline_access even when a refresh token is issued.
    if (offline && grants.includes('offline_access'))
        grants.splice(grants.indexOf('offline_access'), 1);
    const names = grants.map((s) => (s.startsWith(outlook) ? s.slice(outlook.length) : s));
    if (names.length === 1) return names[0] === permission;
    // The tenant also grants read access. Accept only that pair, in either order.
    return (
        (permission === write || lucieReader) &&
        names.length === 2 &&
        names.includes(write) &&
        names.includes(read)
    );
}

function validRefresh(value: unknown): value is string {
    return typeof value === 'string' && value.length <= 65536 && /^[!-~]+$/.test(value);
}

function exchangeFor({ tenant, client, certPath, keyPath }: ExchangeConfig, request: typeof fetch) {
    if (!guid.test(tenant) || !guid.test(client))
        throw new Error('Expected tenant and client GUIDs');
    const tokenUrl = `https://login.microsoftonline.com/${tenant}/oauth2/v2.0/token`;
    const cert = new X509Certificate(readFileSync(certPath));
    const pem = readFileSync(keyPath, 'utf8').trim();
    if (!pem.startsWith('-----BEGIN PRIVATE KEY-----')) throw new Error('Expected PKCS8 PEM');
    const key = createPrivateKey(pem);
    if (
        key.asymmetricKeyType !== 'rsa' ||
        (key.asymmetricKeyDetails?.modulusLength ?? 0) < 2048 ||
        !cert.checkPrivateKey(key)
    ) {
        throw new Error('Expected a matching RSA certificate and private key (2048 bits or more)');
    }
    const thumbprint = createHash('sha256').update(cert.raw).digest('base64url');

    // The caller has already verified the Office SSO token and authorized the pilot identity.
    async function issue(
        flow: 'read' | 'lucie-read' | 'trial' | 'start' | 'renew',
        credential: string,
    ) {
        if (!credential || /\s/.test(credential)) throw new Error(failed);
        const permission = flow === 'read' || flow === 'lucie-read' ? read : write;
        const offline = flow === 'start' || flow === 'renew';
        let response: Response;
        let data: unknown;
        try {
            const now = Math.floor(Date.now() / 1000);
            const clientAssertion = await new SignJWT()
                .setProtectedHeader({ alg: 'PS256', typ: 'JWT', 'x5t#S256': thumbprint })
                .setIssuer(client)
                .setSubject(client)
                .setAudience(tokenUrl)
                .setJti(randomUUID())
                .setIssuedAt(now)
                .setNotBefore(now)
                .setExpirationTime(now + 300)
                .sign(key);
            response = await request(tokenUrl, {
                method: 'POST',
                redirect: 'error',
                credentials: 'omit',
                cache: 'no-store',
                signal: AbortSignal.timeout(8000),
                body: new URLSearchParams({
                    client_id: client,
                    client_assertion_type: 'urn:ietf:params:oauth:client-assertion-type:jwt-bearer',
                    client_assertion: clientAssertion,
                    scope: outlook + permission + (offline ? ' offline_access' : ''),
                    ...(flow === 'renew'
                        ? { grant_type: 'refresh_token', refresh_token: credential }
                        : {
                              grant_type: 'urn:ietf:params:oauth:grant-type:jwt-bearer',
                              assertion: credential,
                              requested_token_use: 'on_behalf_of',
                          }),
                }),
            });
            data = await response.json();
        } catch {
            // Transport and parser exceptions can contain fragments of tokens.
            throw new Error(failed);
        }
        if (response.redirected || !data || typeof data !== 'object' || Array.isArray(data)) {
            throw new Error(failed);
        }
        const result = data as Record<string, unknown>;
        if (response.status !== 200 || 'error' in result) throw providerError(result);
        // Outlook owns the opaque token. Check only the grant reported by the token endpoint.
        if (
            result.token_type !== 'Bearer' ||
            !matchesGrant(result.scope, permission, offline, flow === 'lucie-read') ||
            typeof result.access_token !== 'string' ||
            !/^[a-zA-Z0-9._~+/-]+=*$/.test(result.access_token)
        ) {
            throw new Error(failed);
        }
        return { access: result.access_token, refresh: result.refresh_token };
    }
    return { issue, cert, key };
}

interface CampaignTokens {
    access: string;
    refresh: string;
}

export interface CampaignExchange {
    start(assertion: string): Promise<CampaignTokens>;
    renew(refresh: string): Promise<CampaignTokens>;
    seal(refresh: string, context: string): string;
    unseal(envelope: string, context: string): string;
}

// Only an approved campaign worker can request a renewable delegation. Each caller
// checks the Office identity and supplies the job's immutable context.
export function createCampaignExchange(
    config: ExchangeConfig,
    request: typeof fetch = fetch,
): CampaignExchange {
    const { issue, cert, key } = exchangeFor(config, request);
    function aad(context: string) {
        if (!context) throw new Error(failed);
        return Buffer.from(
            JSON.stringify([
                context.startsWith('["group-pf",') ? 'group-pf-v1' : 'lucie-pf-2027-v1',
                config.tenant,
                config.client,
                context,
            ]),
        );
    }
    return {
        async start(assertion) {
            const { access, refresh } = await issue('start', assertion);
            if (!validRefresh(refresh)) throw new Error(failed);
            return { access, refresh };
        },
        async renew(previous) {
            if (!validRefresh(previous)) throw new Error(failed);
            const { access, refresh = previous } = await issue('renew', previous);
            if (!validRefresh(refresh)) throw new Error(failed);
            return { access, refresh };
        },
        seal(refresh, context) {
            if (!validRefresh(refresh)) throw new Error(failed);
            const secret = randomBytes(32);
            try {
                const wrapped = publicEncrypt({ key: cert.publicKey, oaepHash: 'sha256' }, secret);
                const iv = randomBytes(12);
                const cipher = createCipheriv('aes-256-gcm', secret, iv);
                cipher.setAAD(aad(context));
                const content = Buffer.concat([cipher.update(refresh), cipher.final()]);
                return [wrapped, iv, content, cipher.getAuthTag()]
                    .map((part) => part.toString('base64url'))
                    .join('.');
            } catch {
                throw new Error(failed);
            } finally {
                secret.fill(0);
            }
        },
        unseal(envelope, context) {
            let secret: Buffer | undefined;
            try {
                if (envelope.length > 100_000) throw new Error(failed);
                const parts = envelope.split('.');
                if (parts.length !== 4) throw new Error(failed);
                const [wrapped, iv, content, tag] = parts.map((value) => {
                    const bytes = Buffer.from(value, 'base64url');
                    if (!value || bytes.toString('base64url') !== value) throw new Error(failed);
                    return bytes;
                });
                if (iv.length !== 12 || tag.length !== 16) throw new Error(failed);
                secret = privateDecrypt({ key, oaepHash: 'sha256' }, wrapped);
                const decipher = createDecipheriv('aes-256-gcm', secret, iv);
                decipher.setAAD(aad(context));
                decipher.setAuthTag(tag);
                const refresh = Buffer.concat([
                    decipher.update(content),
                    decipher.final(),
                ]).toString();
                if (!validRefresh(refresh)) throw new Error(failed);
                return refresh;
            } catch {
                throw new Error(failed);
            } finally {
                secret?.fill(0);
            }
        },
    };
}
