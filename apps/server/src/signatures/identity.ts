import { createRemoteJWKSet, jwtVerify, type JWTVerifyGetKey } from 'jose';

const officeClients = new Set([
    'ea5a67f6-b6f3-4338-b240-c655ddc3cc8e',
    'd3590ed6-52b3-4102-aeff-aad2292ab01c',
    '93d53678-613d-4013-afc1-62e9e444a0a5',
    'bc59ab01-8403-45c6-8796-ac3ef710b3e3',
]);

// Observing a verified tenant identity never grants permission to fetch a signature.
export type Authenticate = (
    token: string,
    observe?: (oid: string) => void,
) => Promise<'pilot' | 'probe' | false>;

export function pilotAuthenticator(
    tenant = process.env.ADDIN_TENANT_ID,
    audience = process.env.ADDIN_CLIENT_ID,
    pilot = process.env.ADDIN_PILOT_OID,
    keys?: JWTVerifyGetKey,
    probe = process.env.ADDIN_ONLY === 'true' ? process.env.ADDIN_PROBE_OID : undefined,
): Authenticate | undefined {
    if (!tenant || !audience || !pilot) return undefined;
    if (
        probe === pilot ||
        ![tenant, audience, pilot, ...(probe ? [probe] : [])].every((id) =>
            /^[\da-f]{8}-(?:[\da-f]{4}-){3}[\da-f]{12}$/.test(id),
        )
    ) {
        throw new Error('Expected lowercase GUIDs with distinct pilot and probe identities');
    }
    const authority = 'https://login.microsoftonline.com/' + tenant;
    const resolver =
        keys ??
        createRemoteJWKSet(new URL(authority + '/discovery/v2.0/keys'), { timeoutDuration: 2000 });
    return async (token, observe) => {
        try {
            const { payload } = await jwtVerify(token, resolver, {
                issuer: authority + '/v2.0',
                audience,
                algorithms: ['RS256'],
                requiredClaims: ['exp', 'iat', 'nbf', 'sub'],
            });
            if (
                payload.ver !== '2.0' ||
                payload.tid !== tenant ||
                typeof payload.scp !== 'string' ||
                !payload.scp.split(' ').includes('access_as_user') ||
                typeof payload.azp !== 'string' ||
                !officeClients.has(payload.azp)
            )
                return false;
            if (
                typeof payload.oid !== 'string' ||
                !/^[\da-f]{8}-(?:[\da-f]{4}-){3}[\da-f]{12}$/.test(payload.oid)
            )
                return false;
            observe?.(payload.oid);
            if (payload.oid === pilot) return 'pilot';
            return probe && payload.oid === probe ? 'probe' : false;
        } catch {
            return false;
        }
    };
}
