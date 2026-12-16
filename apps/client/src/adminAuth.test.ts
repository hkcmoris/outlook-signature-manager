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
