import { Router, json, type Request } from 'express';
import { PILOT_EMAIL } from '@outlook-signature-manager/shared';
import { Problem, inputFrom } from '../signatures/html.js';
import type { SignatureStore, Change } from '../signatures/store.js';
import type { Authenticate } from '../signatures/identity.js';

function localAdmin(req: Request): boolean {
    const host = req.get('host') ?? '';
    const origin = req.get('origin');
    return (
        req.socket.remoteAddress === '127.0.0.1' &&
        /^(localhost|127\.0\.0\.1)(:\d+)?$/i.test(host) &&
        (!origin || origin === 'http://' + host || origin === 'https://' + host) &&
        !req.get('forwarded') &&
        !req.get('x-forwarded-for') &&
        !req.get('x-forwarded-host') &&
        (!req.get('sec-fetch-site') || req.get('sec-fetch-site') === 'same-origin') &&
        req.get('X-Signature-Admin') === '1'
    );
}

export function signatureRouter(store: SignatureStore, authenticate?: Authenticate): Router {
    const router = Router();
    router.use((_req, res, next) => {
        res.set('Cache-Control', 'no-store');
        next();
    });

    router.get('/signature', async (req, res) => {
        if (store.mode !== 'pilot' || !authenticate) {
            res.sendStatus(204);
            return;
        }
        const token = req.get('authorization')?.match(/^Bearer (\S+)$/i)?.[1];
        if (!token || !(await authenticate(token)))
            throw new Problem(401, 'Neplatná identita doplňku.');
        // Only accept the two success callbacks from a verified pilot identity.
        // No message identifiers or signature data are part of the acknowledgement.
        if ('event' in req.query) {
            const event = req.query.event;
            if (
                !store.addinOnly ||
                Object.keys(req.query).length !== 1 ||
                (event !== 'applied-new' && event !== 'applied-reply')
            ) {
                throw new Problem(400, 'Neplatné potvrzení doplňku.');
            }
            res.sendStatus(204);
            return;
        }
        const { sender, mode } = req.query;
        if (typeof sender !== 'string' || sender.toLowerCase() !== PILOT_EMAIL) {
            res.sendStatus(204);
            return;
        }
        if (mode !== 'new' && mode !== 'reply') throw new Problem(400, 'Neznámý typ zprávy.');
        const html = store.signature(PILOT_EMAIL, mode);
        if (!html) res.sendStatus(204);
        else res.json({ html });
    });

    if (store.addinOnly) return router;

    router.use((req, _res, next) => {
        if (!localAdmin(req)) throw new Problem(403, 'Administrace je dostupná jen místně.');
        next();
    }, adminRouter(store));
    return router;
}

// Each host authenticates the request before mounting these shared operations.
export function adminRouter(store: SignatureStore): Router {
    const router = Router();
    router.use(json({ limit: '512kb' }));

    router.get('/dashboard', (_req, res) => {
        res.json(store.dashboard());
    });

    function mutation(
        path: string,
        command: (params: Record<string, string>, body: Record<string, unknown>) => Change,
    ): void {
        router.post(path, (req, res) => {
            if (
                !req.is('application/json') ||
                !req.body ||
                typeof req.body !== 'object' ||
                Array.isArray(req.body)
            ) {
                throw new Problem(400, 'Očekávám objekt JSON.');
            }
            const body = req.body as Record<string, unknown>;
            const action = command(req.params as Record<string, string>, body);
            res.status(action.action === 'import' ? 201 : 200).json(
                store.change(body.revision, action),
            );
        });
    }

    mutation('/accounts/:email/versions', ({ email }, body) => ({
        action: 'import',
        email,
        input: inputFrom(body),
    }));
    mutation('/accounts/:email/versions/:version/verify', ({ email, version }) => ({
        action: 'verify',
        email,
        version,
    }));
    mutation('/accounts/:email/resolve', ({ email }, { keep }) => {
        if (keep !== 'baseline' && keep !== 'current')
            throw new Problem(422, 'Vyberte verzi k zachování.');
        return { action: 'resolve', email, keep };
    });
    for (const action of ['assign', 'restore'] as const) {
        mutation('/campaign/' + action, (_params, { email, group }) => {
            if (typeof email === 'string' && group === undefined)
                return { action, target: { email } };
            if (typeof group === 'string' && email === undefined)
                return { action, target: { group } };
            throw new Problem(422, 'Vyberte jeden účet nebo jednu skupinu.');
        });
    }
    mutation('/campaign/end', () => ({ action: 'end' }));
    return router;
}
