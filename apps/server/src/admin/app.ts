import { createHash, randomBytes } from 'node:crypto';
import express, { type Express, type NextFunction, type Request, type Response } from 'express';

import { adminRouter, type ReadStatus } from '../routes/signatureRouter.js';
import { Problem } from '../signatures/html.js';
import type { SignatureStore } from '../signatures/store.js';
import type { AdminIdentity } from './entra.js';
import type { ReadActivation } from './activation.js';
import type { MailboxDirectory } from '../signatures/directory.js';

const origin = 'https://outlook.hgmann.local';
const cookie = '__Host-HagemannAdmin';
const cookieOptions = { secure: true, httpOnly: true, sameSite: 'lax', path: '/' } as const;
const loginMs = 5 * 60_000;
const sessionMs = 30 * 60_000;

interface Login {
    state: string;
    nonce: string;
    verifier: string;
    expires: number;
}

function random(): string {
    return randomBytes(32).toString('base64url');
}

function handle(req: Request): string {
    const matches = req.headers.cookie
        ?.split(';')
        .map((part) => part.trim())
        .filter((part) => part.startsWith(cookie + '='));
    if (matches?.length !== 1) return '';
    const id = matches[0].slice(cookie.length + 1);
    return /^[a-zA-Z0-9_-]{43}$/.test(id) ? id : '';
}

function sameOrigin(req: Request): boolean {
    const site = req.get('Sec-Fetch-Site');
    const source = req.get('Origin');
    return (
        (site === undefined || site === 'same-origin') &&
        (source === origin ||
            (source === undefined && (req.method === 'GET' || req.method === 'HEAD')))
    );
}

export function createAdminApp(
    store: SignatureStore,
    identity: AdminIdentity,
    assets: string,
    clock: () => number = Date.now,
    readActivation?: ReadActivation,
    directory?: Pick<MailboxDirectory, 'present'>,
    readRoaming?: ReadStatus,
): Express {
    if (store.addinOnly) throw new Error('Administration requires a writable signature store');
    const app = express();
    app.disable('x-powered-by');
    app.disable('etag');
    app.enable('case sensitive routing');
    app.enable('strict routing');

    const transactions = new Map<string, Login>();
    const sessions = new Map<string, number>();
    app.use((_req, res, next) => {
        res.set({
            'Cache-Control': 'no-store',
            'X-Content-Type-Options': 'nosniff',
            'X-Frame-Options': 'DENY',
            'Referrer-Policy': 'no-referrer',
            'Content-Security-Policy': [
                "default-src 'none'",
                "script-src 'self'",
                "style-src 'self' 'unsafe-inline'",
                'img-src https: data:',
                "connect-src 'self'",
                "frame-src 'self'",
                "frame-ancestors 'none'",
                "base-uri 'none'",
                "form-action 'none'",
            ].join('; '),
        });
        const now = clock();
        for (const [id, tx] of transactions) if (tx.expires <= now) transactions.delete(id);
        for (const [id, expires] of sessions) if (expires <= now) sessions.delete(id);
        next();
    });

    const files = { root: assets, cacheControl: false, lastModified: false, acceptRanges: false };
    app.get('/', (_req, res) => res.sendFile('index.html', files));
    app.get(/^\/assets\/[a-zA-Z0-9_-]+\.(?:css|js)$/, (req, res) =>
        res.sendFile(req.path.slice(1), files),
    );

    // Express normally routes HEAD to GET. Do not start or consume a login on a probe.
    app.head(['/auth/login', '/auth/callback'], (_req, res) => res.sendStatus(405));
    app.get('/auth/login', (req, res) => {
        if (!sameOrigin(req)) return res.sendStatus(403);
        const previous = handle(req);
        transactions.delete(previous);
        sessions.delete(previous);
        if (transactions.size >= 128) return res.sendStatus(429);
        const id = random();
        const tx = {
            state: random(),
            nonce: random(),
            verifier: random(),
            expires: clock() + loginMs,
        };
        const challenge = createHash('sha256').update(tx.verifier).digest('base64url');
        const target = identity.authorize(tx.state, tx.nonce, challenge);
        transactions.set(id, tx);
        res.cookie(cookie, id, { ...cookieOptions, maxAge: loginMs });
        res.redirect(target);
    });

    // The top-level GET from Microsoft is cross-site. Require both the cookie and the state.
    app.get('/auth/callback', async (req, res) => {
        const id = handle(req);
        const tx = transactions.get(id);
        if (!tx || req.query.state !== tx.state) {
            if (id && !tx && !sessions.has(id)) res.clearCookie(cookie, cookieOptions);
            return res.redirect('/?auth=expired');
        }
        transactions.delete(id); // Consume before any asynchronous work.
        const reject = (reason: 'failed' | 'denied' | 'expired') => {
            res.clearCookie(cookie, cookieOptions);
            res.redirect('/?auth=' + reason);
        };
        const { code, error } = req.query;
        if (error === 'access_denied') return reject('denied');
        if (error !== undefined || typeof code !== 'string' || !code) return reject('failed');
        try {
            if (!(await identity.redeem(code, tx.verifier, tx.nonce))) return reject('denied');
        } catch {
            return reject('failed');
        }
        if (clock() >= tx.expires) return reject('expired');
        if (sessions.size >= 128) return reject('failed');
        const session = random();
        sessions.set(session, clock() + sessionMs);
        res.cookie(cookie, session, { ...cookieOptions, maxAge: sessionMs });
        res.redirect('/');
    });

    app.get('/auth/session', (req, res) => {
        if (!sameOrigin(req)) return res.sendStatus(403);
        if (!sessions.has(handle(req))) return res.sendStatus(401);
        res.json({ email: 'admin@hagemann.cz' });
    });

    function authenticated(req: Request, res: Response, next: NextFunction): void {
        if (!sessions.has(handle(req))) {
            res.sendStatus(401);
            return;
        }
        // HTTP.sys only forwards this custom header on the existing dashboard route.
        // Keep the same origin and session checks for single-snapshot reads.
        const marker = req.get('X-Signature-Admin');
        const detail =
            req.method === 'GET' && req.originalUrl === '/api/v1/dashboard'
                ? marker?.match(/^1;(roaming|group-pf)=([a-f0-9]{64})$/)
                : undefined;
        if (!sameOrigin(req) || (marker !== '1' && !detail)) {
            res.sendStatus(403);
            return;
        }
        if (detail) {
            if (detail[1] === 'group-pf') res.locals.groupPfDigest = detail[2];
            else res.locals.roamingDigest = detail[2];
        }
        next();
    }

    app.post('/auth/logout', authenticated, (req, res) => {
        sessions.delete(handle(req));
        res.clearCookie(cookie, cookieOptions);
        res.sendStatus(204);
    });
    app.all('/api/v1/signature', (_req, res) => res.sendStatus(404));
    app.use('/api/v1', authenticated, adminRouter(store, readActivation, directory, readRoaming));
    app.use((_req, res) => res.sendStatus(404));
    app.use((error: unknown, _req: Request, res: Response, _next: NextFunction) => {
        // Never log a callback URL, cookie, login failure or signature content.
        if (error instanceof Problem) {
            res.status(error.status).json({ error: { message: error.message } });
            return;
        }
        const status = error && typeof error === 'object' && 'status' in error ? error.status : 500;
        if (status === 404) return res.sendStatus(404);
        if (status === 400 || status === 413 || status === 415) {
            return res
                .status(status)
                .json({ error: { message: 'Poškozený nebo příliš velký vstup.' } });
        }
        res.status(500).json({ error: { message: 'Vnitřní chyba služby.' } });
    });
    return app;
}
