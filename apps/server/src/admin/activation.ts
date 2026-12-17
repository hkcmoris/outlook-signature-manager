import { get } from 'node:https';
import { getCACertificates } from 'node:tls';
import type { IncomingHttpHeaders } from 'node:http';
import type { Account } from '@outlook-signature-manager/shared';

type Counters = NonNullable<Account['activation']>;
export type ReadActivation = () => Promise<Counters | null>;

export function parseActivation(headers: IncomingHttpHeaders): Counters | null {
    const automatic = headers['x-hagemann-probe-auto'];
    const manual = headers['x-hagemann-probe-manual'];
    const valid = (value: unknown) =>
        typeof value === 'string' &&
        /^\d{1,16}$/.test(value) &&
        Number.isSafeInteger(Number(value));
    if (!valid(automatic) || !valid(manual)) return null;
    return { automatic: Number(automatic), manual: Number(manual) };
}

// Service-local HTTP.sys endpoint. Never forward the browser's headers or cookies.
export const readFormsActivation: ReadActivation = () =>
    new Promise((resolve) => {
        const request = get(
            {
                hostname: '192.168.1.112',
                servername: 'win-abra.hgmann.local',
                port: 3187,
                path: '/pilot-counters',
                headers: { Host: 'win-abra.hgmann.local:3187' },
                ca: getCACertificates('system'),
                agent: false,
                signal: AbortSignal.timeout(1500),
            },
            (response) => {
                response.on('error', () => resolve(null));
                response.resume();
                resolve(response.statusCode === 200 ? parseActivation(response.headers) : null);
            },
        );
        request.on('error', () => resolve(null));
    });
