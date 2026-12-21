import type { Dashboard, GroupPfPreview, RoamingSnapshot } from '@outlook-signature-manager/shared';

export const authMessages = {
    denied: 'Tento účet nemá oprávnění ke správě podpisů. Přihlaste se účtem správce.',
    failed: 'Přihlášení se nezdařilo. Zkuste to prosím znovu.',
    expired: 'Platnost přihlášení vypršela. Přihlaste se znovu.',
    logout: 'Odhlásili jste se ze správy podpisů.',
    unavailable: 'Přihlášení se nepodařilo ověřit. Zkontrolujte připojení a obnovte stránku.',
};

export type Session =
    | { authenticated: true; email: string }
    | { authenticated: false; reason?: keyof typeof authMessages };

export function requiresSession(origin: string): boolean {
    return origin === 'https://outlook.hgmann.local';
}

export async function checkSession(search: string, send = fetch): Promise<Session> {
    const reason = new URLSearchParams(search).get('auth');
    if (reason === 'denied' || reason === 'failed' || reason === 'expired' || reason === 'logout') {
        return { authenticated: false, reason };
    }

    try {
        const response = await send('/auth/session', {
            headers: { 'X-Signature-Admin': '1' },
            credentials: 'same-origin',
            cache: 'no-store',
            redirect: 'error',
            signal: AbortSignal.timeout(10000),
        });
        if (response.status === 401) return { authenticated: false };
        if (response.status === 403) return { authenticated: false, reason: 'denied' };
        if (response.status === 200) {
            const body: unknown = await response.json();
            if (
                body &&
                typeof body === 'object' &&
                'email' in body &&
                typeof body.email === 'string' &&
                body.email.trim()
            ) {
                return { authenticated: true, email: body.email.trim() };
            }
        }
    } catch {
        // A failed session lookup must never unlock the dashboard.
    }
    return { authenticated: false, reason: 'unavailable' };
}

export async function logout(send = fetch): Promise<void> {
    const response = await send('/auth/logout', {
        method: 'POST',
        headers: { 'X-Signature-Admin': '1' },
        credentials: 'same-origin',
        cache: 'no-store',
        redirect: 'error',
        signal: AbortSignal.timeout(10000),
    });
    if (response.status !== 204 && response.status !== 401) throw new Error('Logout failed');
}

function checkAdminSession(response: Response, onSessionLost?: (session: Session) => void) {
    if (onSessionLost && (response.status === 401 || response.status === 403)) {
        const reason = response.status === 401 ? 'expired' : 'denied';
        onSessionLost({ authenticated: false, reason });
        throw new Error(authMessages[reason]);
    }
}

async function requestDigest(
    kind: 'roaming' | 'group-pf',
    digest: string,
    signal: AbortSignal,
    onSessionLost?: (session: Session) => void,
    send = fetch,
): Promise<unknown> {
    if (!/^[\da-f]{64}$/.test(digest)) throw new Error('Invalid snapshot identifier');
    signal.throwIfAborted();
    const response = await send('/api/v1/dashboard', {
        method: 'GET',
        headers: { 'X-Signature-Admin': '1;' + kind + '=' + digest },
        credentials: 'same-origin',
        redirect: 'error',
        cache: 'no-store',
        signal: AbortSignal.any([signal, AbortSignal.timeout(15000)]),
    });
    signal.throwIfAborted();
    checkAdminSession(response, onSessionLost);
    if (response.status !== 200) throw new Error('Snapshot unavailable');
    const result: unknown = await response.json();
    signal.throwIfAborted();
    return result;
}

export async function requestCloudSnapshot(
    digest: string,
    signal: AbortSignal,
    onSessionLost?: (session: Session) => void,
    send = fetch,
): Promise<RoamingSnapshot> {
    const result = (await requestDigest(
        'roaming',
        digest,
        signal,
        onSessionLost,
        send,
    )) as RoamingSnapshot;
    if (result?.digest !== digest || !Array.isArray(result.signatures)) {
        throw new Error('Unexpected snapshot');
    }
    return result;
}

export async function requestGroupPfPreview(
    digest: string,
    signal: AbortSignal,
    onSessionLost?: (session: Session) => void,
    send = fetch,
): Promise<GroupPfPreview> {
    const result = (await requestDigest(
        'group-pf',
        digest,
        signal,
        onSessionLost,
        send,
    )) as GroupPfPreview;
    if (
        result?.original?.digest !== digest ||
        !Array.isArray(result.original.signatures) ||
        (result.planned !== null &&
            (result.planned?.digest !== result.original.digest ||
                !Array.isArray(result.planned.signatures)))
    ) {
        throw new Error('Unexpected snapshot');
    }
    return result;
}

export async function requestDashboard(
    path: string,
    body?: object,
    onSessionLost?: (session: Session) => void,
    send = fetch,
): Promise<Dashboard> {
    const response = await send('/api/v1/' + path, {
        method: body ? 'POST' : 'GET',
        headers: { 'X-Signature-Admin': '1', 'Content-Type': 'application/json' },
        body: JSON.stringify(body),
        cache: 'no-store',
        credentials: 'same-origin',
        redirect: 'error',
        signal: AbortSignal.timeout(15000),
    });
    checkAdminSession(response, onSessionLost);
    if (!response.ok) {
        const problem = (await response.json()) as { error?: { message?: string } };
        throw new Error(problem.error?.message ?? 'Požadavek selhal (' + response.status + ').');
    }
    return (await response.json()) as Dashboard;
}
