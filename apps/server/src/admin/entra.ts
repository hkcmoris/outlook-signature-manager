import { createHash, createPrivateKey, randomUUID, X509Certificate } from 'node:crypto';
import { readFileSync } from 'node:fs';
import { createRemoteJWKSet, jwtVerify, SignJWT } from 'jose';

import { getRequiredEnv } from '../config/env.js';

export interface AdminIdentity {
    authorize(state: string, nonce: string, challenge: string): string;
    redeem(code: string, verifier: string, nonce: string): Promise<boolean>;
}

function guid(name: string): string {
    const id = getRequiredEnv(name).toLowerCase();
    if (!/^[\da-f]{8}-(?:[\da-f]{4}-){3}[\da-f]{12}$/.test(id)) {
        throw new Error(`Expected a GUID in ${name}`);
    }
    return id;
}

export function adminClient() {
    const tenant = guid('ADMIN_TENANT_ID');
    const client = guid('ADMIN_CLIENT_ID');
    const tokenUrl = `https://login.microsoftonline.com/${tenant}/oauth2/v2.0/token`;

    const cert = new X509Certificate(readFileSync(getRequiredEnv('ADMIN_CERT_PATH')));
    const pem = readFileSync(getRequiredEnv('ADMIN_KEY_PATH'), 'utf8').trim();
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
    function assertion(): Promise<string> {
        const now = Math.floor(Date.now() / 1000);
        return new SignJWT()
            .setProtectedHeader({ alg: 'PS256', typ: 'JWT', 'x5t#S256': thumbprint })
            .setIssuer(client)
            .setSubject(client)
            .setAudience(tokenUrl)
            .setJti(randomUUID())
            .setIssuedAt(now)
            .setNotBefore(now)
            .setExpirationTime(now + 300)
            .sign(key);
    }
    return { tenant, client, tokenUrl, assertion };
}

export function adminIdentity(): AdminIdentity {
    const { tenant, client, tokenUrl, assertion } = adminClient();
    const admin = guid('ADMIN_OID');
    const authority = `https://login.microsoftonline.com/${tenant}`;
    const keys = createRemoteJWKSet(new URL(authority + '/discovery/v2.0/keys'));
    const params = {
        client_id: client,
        redirect_uri: 'https://outlook.hgmann.local/auth/callback',
        scope: 'openid profile',
    };

    return {
        authorize(state, nonce, challenge) {
            const query = new URLSearchParams({
                ...params,
                response_type: 'code',
                response_mode: 'query',
                prompt: 'select_account',
                state,
                nonce,
                code_challenge: challenge,
                code_challenge_method: 'S256',
            });
            return authority + '/oauth2/v2.0/authorize?' + query.toString();
        },

        async redeem(code, verifier, nonce) {
            if (!code || !verifier || !nonce) return false;
            try {
                const response = await fetch(tokenUrl, {
                    method: 'POST',
                    redirect: 'error',
                    signal: AbortSignal.timeout(8000),
                    body: new URLSearchParams({
                        ...params,
                        grant_type: 'authorization_code',
                        code,
                        code_verifier: verifier,
                        client_assertion_type:
                            'urn:ietf:params:oauth:client-assertion-type:jwt-bearer',
                        client_assertion: await assertion(),
                    }),
                });
                if (!response.ok) return false;
                const data: unknown = await response.json();
                if (
                    !data ||
                    typeof data !== 'object' ||
                    !('id_token' in data) ||
                    typeof data.id_token !== 'string'
                ) {
                    return false;
                }
                const { payload } = await jwtVerify(data.id_token, keys, {
                    algorithms: ['RS256'],
                    issuer: authority + '/v2.0',
                    audience: client,
                    requiredClaims: ['exp', 'iat', 'nbf', 'sub', 'nonce'],
                });
                return (
                    payload.ver === '2.0' &&
                    payload.aud === client &&
                    payload.nonce === nonce &&
                    payload.tid === tenant &&
                    payload.oid === admin
                );
            } catch {
                // Never log the callback code, assertion, tokens or upstream errors.
                return false;
            }
        },
    };
}
