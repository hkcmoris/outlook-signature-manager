import { Router, json, type Request } from 'express';
import {
    FORMS_EMAIL,
    LUCIE_EMAIL,
    PF_HTML,
    PILOT_EMAIL,
    type Dashboard,
    type RoamingStatus,
} from '@outlook-signature-manager/shared';
import type { ReadActivation } from '../admin/activation.js';
import type { GroupReader } from '../roaming/archive.js';
import type { MailboxDirectory } from '../signatures/directory.js';
import { Problem, inputFrom } from '../signatures/html.js';
import type { SignatureStore, Change } from '../signatures/store.js';
import type { Authenticate } from '../signatures/identity.js';

type Launch = (token: string, oid: string) => void | Promise<void>;
export type Imports =
    | { pilot: Launch; trial?: Launch }
    | {
          group: (token: string, oid: string, email: string) => Promise<void>;
          ownsPilot?: () => boolean;
      };

export type ReadStatus =
    GroupReader | ((email: typeof PILOT_EMAIL | typeof LUCIE_EMAIL) => RoamingStatus | undefined);

function runImport(action: Launch, token: string, oid: string): void {
    void Promise.resolve()
        .then(() => action(token, oid))
        .catch(() => {
            // A background read must never interrupt compose or log credentials.
        });
}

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
    imports?: Imports,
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
            const email = sender.toLowerCase();
            directory.record(verifiedOid, email, launch);
            // Only observe each mailbox's own automatic compose path. The import
            // verifies both sender and signed OID against direct group membership.
            if (
                imports &&
                'group' in imports &&
                token &&
                launch === 'auto' &&
                ((identity === false && mode === 'activity') ||
                    (mode !== 'activity' &&
                        ((identity === 'pilot' && email === PILOT_EMAIL) ||
                            (identity === 'probe' && email === FORMS_EMAIL))))
            ) {
                runImport(
                    (assertion, oid) => imports.group(assertion, oid, email),
                    token,
                    verifiedOid,
                );
            }
            if (mode === 'activity') {
                res.sendStatus(204);
                // A verified directory member has no publishing role. The trial also
                // requires the pinned OID and matching membership in the fresh roster.
                if (
                    imports &&
                    'trial' in imports &&
                    imports.trial &&
                    token &&
                    identity === false &&
                    launch === 'auto' &&
                    sender.toLowerCase() === LUCIE_EMAIL
                )
                    runImport(imports.trial, token, verifiedOid);
                return;
            }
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
        // Keep verified launch/import above, but never overwrite OM after its migration.
        if (imports && 'group' in imports && imports.ownsPilot?.()) return res.sendStatus(204);
        const html = store.signature(PILOT_EMAIL, mode);
        if (!html) res.sendStatus(204);
        else res.json({ html });

        if (
            imports &&
            'pilot' in imports &&
            store.addinOnly &&
            identity === 'pilot' &&
            token &&
            verifiedOid &&
            req.method === 'GET' &&
            launch === 'auto' &&
            Object.keys(req.query).length === 3
        ) {
            runImport(imports.pilot, token, verifiedOid);
        }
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
    readRoaming?: ReadStatus,
): Router {
    const router = Router();
    router.use(json({ limit: '512kb' }));
    const groupPf =
        store.mode === 'pilot' && typeof readRoaming === 'object' ? readRoaming.groupPf : undefined;

    // Live observations never affect the database revision or campaign decisions.
    async function present(state: Dashboard): Promise<Dashboard> {
        if (state.mode !== 'pilot') return state;
        const forms = state.accounts.find((account) => account.email === FORMS_EMAIL);
        if (forms && readActivation) forms.activation = await readActivation().catch(() => null);
        function status(email: typeof PILOT_EMAIL | typeof LUCIE_EMAIL): RoamingStatus | undefined {
            try {
                return typeof readRoaming === 'function' ? readRoaming(email) : undefined;
            } catch {
                return {
                    state: 'error',
                    attemptedAt: null,
                    syncedAt: null,
                    snapshot: null,
                };
            }
        }
        const pilot = state.accounts.find((account) => account.email === PILOT_EMAIL);
        if (pilot && typeof readRoaming === 'function') pilot.roaming = status(PILOT_EMAIL);
        const view = directory ? directory.present(state) : state;
        // Former members and unfinished restorations remain visible even during a directory outage.
        if (groupPf) view.groupPf = groupPf.dashboard();
        if (readRoaming && view.directory && !view.directory.stale) {
            if (typeof readRoaming === 'function') {
                const trial = view.accounts.find((a) => a.email === LUCIE_EMAIL && a.directoryOnly);
                if (trial) trial.roaming = status(LUCIE_EMAIL);
            } else {
                const statuses = readRoaming.list();
                for (const account of view.accounts) {
                    const summary = statuses.get(account.email);
                    if (!summary) continue;
                    account.roaming = summary;
                    if (account.email !== LUCIE_EMAIL || !account.directoryOnly) continue;
                    if (readRoaming.campaign) {
                        const pfCampaign = readRoaming.campaign.status();
                        if (pfCampaign) account.roaming = { ...summary, pfCampaign };
                    } else if (readRoaming.trial) {
                        const pfTrial = readRoaming.trial.status();
                        if (pfTrial) account.roaming = { ...summary, pfTrial };
                    }
                }
            }
        }
        return view;
    }

    router.get('/dashboard', async (_req, res) => {
        const digest: unknown = res.locals.groupPfDigest;
        if (typeof digest === 'string') {
            const preview = groupPf?.preview(digest);
            if (preview?.original.digest !== digest) return res.sendStatus(404);
            return res.json(preview);
        }
        const hash: unknown = res.locals.roamingDigest;
        if (typeof hash === 'string') {
            const snapshot =
                store.mode === 'pilot' && typeof readRoaming === 'object'
                    ? readRoaming.detail(hash)
                    : undefined;
            if (snapshot?.digest !== hash) return res.sendStatus(404);
            return res.json(snapshot);
        }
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
    // The existing authenticated assignment route is allow-listed by both IIS and HTTP.sys.
    // A roaming command must never fall through to a normal add-in assignment.
    router.post('/campaign/assign', async (req, res, next) => {
        const body = req.body as Record<string, unknown> | undefined;
        if (!body || !Object.hasOwn(body, 'action')) return next();
        const denied = new Problem(403, 'Změna cloudového podpisu není povolena.');
        if (
            req.originalUrl !== '/api/v1/campaign/assign' ||
            !req.is('application/json') ||
            store.mode !== 'pilot' ||
            typeof readRoaming !== 'object' ||
            !directory
        )
            throw denied;
        if (body.action === 'group-pf') {
            const stopping =
                body.operation === 'stop' ||
                body.operation === 'stop-group' ||
                body.operation === 'disconnect';
            if (!groupPf || (!stopping && !store.dashboard().campaign.active)) throw denied;
            groupPf.command(body);
            return res.json(await present(store.dashboard()));
        }
        if (
            body.email !== LUCIE_EMAIL ||
            typeof body.digest !== 'string' ||
            !/^[a-f0-9]{64}$/.test(body.digest) ||
            Object.keys(body).length !== 3 ||
            (body.action !== 'restore-roaming-pf' && !store.dashboard().campaign.active)
        )
            throw denied;
        const { campaign, trial } = readRoaming;
        if (campaign && body.action === 'start-roaming-pf') campaign.start(body.digest);
        else if (campaign && body.action === 'restore-roaming-pf') campaign.restore(body.digest);
        else if (!campaign && trial && body.action === 'test-roaming-pf') trial.queue(body.digest);
        else throw denied;
        res.json(await present(store.dashboard()));
    });

    for (const action of ['assign', 'restore'] as const) {
        mutation('/campaign/' + action, (_params, body) => {
            if (Object.keys(body).some((key) => !['email', 'group', 'revision'].includes(key)))
                throw new Problem(403, 'Neplatný příkaz kampaně.');
            const { email, group } = body;
            if (
                groupPf &&
                (email === PILOT_EMAIL ||
                    (typeof group === 'string' &&
                        store
                            .dashboard()
                            .accounts.some((a) => a.email === PILOT_EMAIL && a.group === group))) &&
                groupPf.dashboard().rows.some((row) => row.email === PILOT_EMAIL && row.migrated)
            ) {
                throw new Problem(409, 'Podpis OM se už spravuje v části PF 2027 v Outlooku.');
            }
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
