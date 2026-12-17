import { Router, json, type Request } from 'express';
import {
    FORMS_EMAIL,
    PF_HTML,
    PILOT_EMAIL,
    type Dashboard,
} from '@outlook-signature-manager/shared';
import type { ReadActivation } from '../admin/activation.js';
import type { MailboxDirectory } from '../signatures/directory.js';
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

export function signatureRouter(
    store: SignatureStore,
    authenticate?: Authenticate,
    directory?: Pick<MailboxDirectory, 'record'>,
): Router {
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
        let verifiedOid: string | undefined;
        const identity =
            token &&
            (await authenticate(token, (oid) => {
                verifiedOid = oid;
            }));
        const { sender, mode, launch } = req.query;
        if (
            directory &&
            store.addinOnly &&
            verifiedOid &&
            req.method === 'GET' &&
            Object.keys(req.query).length === 3 &&
            typeof sender === 'string' &&
            (launch === 'auto' || launch === 'manual') &&
            (mode === 'activity' ||
                ((identity === 'pilot' || identity === 'probe') &&
                    (mode === 'new' || mode === 'reply')))
        ) {
            // The directory also checks the exact pair of sender and verified object ID.
            directory.record(verifiedOid, sender.toLowerCase(), launch);
            if (mode === 'activity') return res.sendStatus(204);
        }
        if (mode === 'activity') return res.sendStatus(verifiedOid ? 400 : 401);
        if (identity === 'probe' && store.addinOnly && !('event' in req.query)) {
            // A delegate changing From must not count as a launch for this mailbox.
            if (
                req.method === 'GET' &&
                Object.keys(req.query).length === 3 &&
                typeof sender === 'string' &&
                sender.toLowerCase() === FORMS_EMAIL &&
                (mode === 'new' || mode === 'reply') &&
                (launch === 'auto' || launch === 'manual')
            ) {
                res.set('X-Hagemann-Probe', launch);
                if (store.signature(FORMS_EMAIL, mode) === PF_HTML) {
                    res.json({ html: PF_HTML });
                    return;
                }
            }
            res.sendStatus(204);
            return;
        }
        if (identity !== 'pilot' && !(identity === 'probe' && store.addinOnly))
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
            if (
                identity === 'probe' &&
                store.signature(FORMS_EMAIL, event === 'applied-new' ? 'new' : 'reply') !== PF_HTML
            )
                throw new Problem(401, 'Neplatné potvrzení doplňku.');
            res.sendStatus(204);
            return;
        }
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
export function adminRouter(
    store: SignatureStore,
    readActivation?: ReadActivation,
    directory?: Pick<MailboxDirectory, 'present'>,
): Router {
    const router = Router();
    router.use(json({ limit: '512kb' }));

    // Live counters do not affect the database revision or any campaign decision.
    async function present(state: Dashboard): Promise<Dashboard> {
        if (state.mode !== 'pilot') return state;
        const forms = state.accounts.find((account) => account.email === FORMS_EMAIL);
        if (forms && readActivation) forms.activation = await readActivation().catch(() => null);
        return directory ? directory.present(state) : state;
    }

    router.get('/dashboard', async (_req, res) => {
        res.json(await present(store.dashboard()));
    });

    function mutation(
        path: string,
        command: (params: Record<string, string>, body: Record<string, unknown>) => Change,
    ): void {
        router.post(path, async (req, res) => {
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
                await present(store.change(body.revision, action)),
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
