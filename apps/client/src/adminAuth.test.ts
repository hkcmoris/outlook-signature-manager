/// <reference types="node" />
import { deepStrictEqual, doesNotMatch, match, rejects, strictEqual } from 'node:assert/strict';
import { test } from 'node:test';
import { createElement } from 'react';
import { renderToStaticMarkup } from 'react-dom/server';
import { SignIn } from './SignIn.js';
import {
    authMessages,
    checkSession,
    logout,
    requestCloudSnapshot,
    requestDashboard,
    requiresSession,
    type Session,
} from './adminAuth.js';

void test('only the hosted HTTPS origin requests an Entra session', () => {
    strictEqual(requiresSession('https://outlook.hgmann.local'), true);
    for (const origin of [
        'http://127.0.0.1:3000',
        'http://localhost:5173',
        'https://localhost:3000',
    ]) {
        strictEqual(requiresSession(origin), false);
    }
});

void test('sign-in outcomes show fixed Czech messages without automatic login or private data', async () => {
    for (const reason of ['denied', 'failed', 'expired', 'logout'] as const) {
        let calls = 0;
        const session = await checkSession(
            '?auth=' + reason + '&email=unknown@example.test',
            () => {
                calls++;
                return Promise.resolve(Response.json({ email: 'unknown@example.test' }));
            },
        );
        strictEqual(calls, 0);
        deepStrictEqual(session, { authenticated: false, reason });
        const html = renderToStaticMarkup(
            createElement(SignIn, { session: { authenticated: false, reason } }),
        );
        strictEqual(html.includes(authMessages[reason]), true);
        match(html, /href="\/auth\/login"/);
        match(html, /href="\/status"/);
        doesNotMatch(html, /@|\/api|Zaměstnanci/);
    }
});

void test('only a successful session response with an email enables the hosted UI', async () => {
    const email = 'admin@example.test';
    const session = await checkSession('', (path, options) => {
        strictEqual(path, '/auth/session');
        strictEqual(options?.cache, 'no-store');
        strictEqual(options?.credentials, 'same-origin');
        return Promise.resolve(Response.json({ email }));
    });
    deepStrictEqual(session, { authenticated: true, email });
    for (const response of [
        new Response(null, { status: 401 }),
        Response.json({ email: ' ' }),
        new Response('offline'),
    ]) {
        strictEqual((await checkSession('', () => Promise.resolve(response))).authenticated, false);
    }
});

void test('401 hides the workspace on a failed dashboard read or mutation', async () => {
    for (const payload of [undefined, { revision: 1 }]) {
        let lost: Session | undefined;
        await rejects(
            requestDashboard(
                'dashboard',
                payload,
                (next) => {
                    lost = next;
                },
                (_path, options) => {
                    strictEqual(new Headers(options?.headers).get('X-Signature-Admin'), '1');
                    strictEqual(options?.method, payload ? 'POST' : 'GET');
                    return Promise.resolve(new Response(null, { status: 401 }));
                },
            ),
            /vypršela/,
        );
        deepStrictEqual(lost, { authenticated: false, reason: 'expired' });
    }
});

void test('logout posts with the same-origin session and admin header', async () => {
    await logout((path, options) => {
        strictEqual(path, '/auth/logout');
        strictEqual(options?.method, 'POST');
        strictEqual(options?.credentials, 'same-origin');
        strictEqual(new Headers(options?.headers).get('X-Signature-Admin'), '1');
        return Promise.resolve(new Response(null, { status: 204 }));
    });
    await rejects(logout(() => Promise.resolve(new Response(null, { status: 500 }))));
});

void test('the cloud preview uses only the pinned digest and the same-origin admin session', async () => {
    const digest = '0e'.repeat(32);
    const signal = new AbortController().signal;
    const copy = {
        digest,
        signatures: [],
        newMessage: '',
        replyAndForward: '',
        createdAt: '2026-12-17T12:00:00Z',
    };
    const snapshot = await requestCloudSnapshot(digest, signal, undefined, (path, options) => {
        strictEqual(path, '/api/v1/dashboard');
        strictEqual(options?.method, 'GET');
        strictEqual(options?.credentials, 'same-origin');
        strictEqual(options?.cache, 'no-store');
        strictEqual(options?.redirect, 'error');
        strictEqual(options?.body, undefined);
        strictEqual(new Headers(options?.headers).get('X-Signature-Admin'), '1;roaming=' + digest);
        return Promise.resolve(Response.json(copy));
    });
    deepStrictEqual(snapshot, copy);
    for (const invalid of ['a'.repeat(63), digest + 'a', 'user@example.test', 'Z'.repeat(64)]) {
        await rejects(
            requestCloudSnapshot(invalid, signal, undefined, () => {
                throw new Error('Invalid request sent');
            }),
            /Invalid snapshot identifier/,
        );
    }
    for (const response of [
        new Response(null, { status: 404 }),
        Response.json({ ...copy, digest: 'c'.repeat(64) }),
        Response.json({ accounts: [] }),
    ]) {
        await rejects(
            requestCloudSnapshot(digest, signal, undefined, () => Promise.resolve(response)),
            /Snapshot unavailable|Unexpected snapshot/,
        );
    }
});

void test('expired preview requests lock the workspace and switching away ignores stale replies', async () => {
    for (const status of [200, 401, 403]) {
        for (const cancel of [true, false]) {
            const controller = new AbortController();
            const digest = '2'.repeat(64);
            let lost: Session | undefined;
            const result = requestCloudSnapshot(
                digest,
                controller.signal,
                (session) => {
                    lost = session;
                },
                () => {
                    if (cancel) controller.abort();
                    return Promise.resolve(Response.json({ digest, signatures: [] }, { status }));
                },
            );
            if (cancel) {
                await rejects(result, { name: 'AbortError' });
                strictEqual(lost, undefined);
            } else if (status === 200) {
                strictEqual((await result).digest, digest);
                strictEqual(lost, undefined);
            } else {
                await rejects(result);
                deepStrictEqual(lost, {
                    authenticated: false,
                    reason: status === 401 ? 'expired' : 'denied',
                });
            }
        }
    }
});
