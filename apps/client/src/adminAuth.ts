import type { Dashboard } from '@outlook-signature-manager/shared';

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
        signal: AbortSignal.timeout(15000),
    });
    if (onSessionLost && (response.status === 401 || response.status === 403)) {
        const reason = response.status === 401 ? 'expired' : 'denied';
        onSessionLost({ authenticated: false, reason });
        throw new Error(authMessages[reason]);
    }
    if (!response.ok) {
        const problem = (await response.json()) as { error?: { message?: string } };
        throw new Error(problem.error?.message ?? 'Požadavek selhal (' + response.status + ').');
    }
    return (await response.json()) as Dashboard;
}
