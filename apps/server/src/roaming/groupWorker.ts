import { isDeepStrictEqual } from 'node:util';
import { PILOT_EMAIL } from '@outlook-signature-manager/shared';
import { digest, originalByDigest, recordAttempt } from './archive.js';
import type { groupExchange } from './groupExchange.js';
import {
    end,
    memberMap,
    ongoing,
    permitted,
    readControl,
    readReceipt,
    saveReceipt,
    selected,
    type Job,
    type Settings,
    type Receipt,
} from './groupJobs.js';
import {
    activateLogoCopy,
    groupPlan,
    prepareGroupCopies,
    prepareLogoCopy,
    switchGroupDefaults,
    verifyStoredCopies,
    verifyStoredLogoCopy,
} from './groupWriter.js';
import { logoApproval, logoPlan } from './logoInstall.js';
import type { CampaignExchange } from './obo.js';
import { readMember, type RoamingData } from './ows.js';
import { PfWriteError } from './pfWriter.js';

interface Services {
    exchange: () => CampaignExchange;
    exception: ReturnType<typeof groupExchange>;
    request?: typeof fetch;
    prepare?: typeof prepareGroupCopies;
    change?: typeof switchGroupDefaults;
    read?: typeof readMember;
}

type Launch = { email: string; oid: string; assertion: string };
const changed = 'Obsah nebo výchozí volby se změnily. Zkontrolujte podpis v Outlooku.';
const unavailable = 'Služba je dočasně nedostupná. Pokus se zopakuje.';
const authentication = 'Zkontrolujte souhlas pro zápis a znovu otevřete zprávu v Outlooku.';
const awaiting = 'Čeká na automatické spuštění doplňku ve schránce.';
const checkExchange = 'Čeká na ověření výjimky Exchange.';
const conflict = () => new PfWriteError('conflict');

export function groupWorker(settings: Settings, services: Services) {
    const { clock, directory } = settings;
    const {
        request = fetch,
        read = readMember,
        prepare = prepareGroupCopies,
        change = switchGroupDefaults,
    } = services;
    const busy = new Set<string>();

    async function processJob(job: Job, launch?: Launch) {
        const { id, oid, email, variant, baseline } = job;
        if (!permitted(settings, job) || busy.has(id)) return;
        const owner = { directory, oid, email };
        const context = JSON.stringify(['group-pf', oid, email, id]);
        const saved = readReceipt(settings, job);
        const previous = JSON.stringify(saved);
        if (saved.state === 'disconnected' && saved.exchange === 'none') return;
        const roster = memberMap(settings);
        const sameOwner = roster?.get(email)?.oid === oid;
        const reassigned = roster?.has(email) && !sameOwner;
        if (roster && !sameOwner) saved.departed = true;
        const disconnect = saved.departed || job.intent === 'disconnect';
        const control = readControl(settings);
        const stopping = disconnect || job.intent === 'stop' || !ongoing(settings, control);
        const activate = selected(control, job);
        const wantsCopy = job.verified && (activate || job.intent === 'prepare');
        const previouslyActive = saved.pending;
        const now = clock();
        const retry = !!saved.nextAttempt && saved.nextAttempt > now && !launch;
        if (retry && (!stopping || saved.state === 'restoring') && !saved.departed) return;
        if (!job.approved && !stopping) return;

        function report(state: Receipt['state'], reason?: string) {
            saved.state = state;
            saved.reason = reason;
            saveReceipt(settings, saved);
        }
        function current() {
            const latest = readControl(settings);
            const item = latest.jobs.find((j) => j.id === id);
            if (!item || !isDeepStrictEqual(item, job)) throw new Error('Review changed');
            return latest;
        }
        function beforeWrite() {
            const latest = current();
            if (
                !ongoing(settings, latest) ||
                memberMap(settings)?.get(email)?.oid !== oid ||
                saved.departed ||
                !job.approved ||
                !job.verified ||
                job.intent === 'disconnect' ||
                job.intent === 'stop' ||
                (activate && !selected(latest, job))
            )
                throw new Error('Stopped');
        }
        function exception(action: 'exclude' | 'revert') {
            return services.exception({ id, email, oid, action });
        }
        function archive(data: RoamingData) {
            const stamp = new Date(clock()).toISOString();
            recordAttempt(owner, stamp, stamp, { state: 'ok', data });
            return digest(oid, email, JSON.stringify(data));
        }
        function finish() {
            if (disconnect) delete saved.sealed;
            // Keep a deliberate stop excluded until the transport rule expires. A
            // confirmed departure restores only the rule's original behaviour.
            const reverting = saved.departed || clock() >= end;
            if (saved.exchange !== 'none' && reverting) {
                const result = exception('revert');
                saved.exchange =
                    result === 'ready' ? 'none' : result === 'error' ? 'error' : 'reverting';
            } else if (
                !reverting &&
                sameOwner &&
                (saved.exchange !== 'none' ||
                    (job.approved &&
                        job.verified &&
                        job.intent === 'stop' &&
                        email !== PILOT_EMAIL))
            ) {
                // A manual opt-out must also suppress the temporary transport footer.
                saved.exchange = exception('exclude');
            }
            const state = disconnect ? 'disconnected' : 'restored';
            const reason =
                saved.exchange === 'error'
                    ? 'Zkontrolujte výjimku Exchange. Stav pravidla se nepodařilo ověřit.'
                    : saved.exchange === 'waiting'
                      ? 'Výjimka ještě není účinná. Exchange může přidat PF.'
                      : saved.exchange === 'reverting'
                        ? 'Čeká na návrat původní výjimky Exchange.'
                        : !reverting && saved.exchange === 'none'
                          ? 'Schránka nebyla přepnuta. Původní způsob přidání PF může zůstat aktivní.'
                          : undefined;
            if (
                saved.state !== state ||
                saved.reason !== reason ||
                JSON.stringify(saved) !== previous
            )
                report(state, reason);
        }

        let auth = false;
        async function access() {
            auth = true;
            const exchange = services.exchange();
            let refresh: string;
            if (!saved.sealed || (launch && saved.reason === authentication)) {
                if (!launch || !sameOwner || (disconnect && !saved.pending))
                    throw new Error('Launch required');
                const initial = await exchange.start(launch.assertion);
                refresh = exchange.unseal(exchange.seal(initial.refresh, context), context);
            } else refresh = exchange.unseal(saved.sealed, context);
            const tokens = await exchange.renew(refresh);
            if (!saved.pending) {
                current();
                if (memberMap(settings)?.get(email)?.oid !== oid) throw new Error('Not a member');
            }
            saved.sealed = exchange.seal(tokens.refresh, context);
            saved.lastCheck = clock();
            saveReceipt(settings, saved);
            auth = false;
            return tokens.access;
        }

        busy.add(id);
        try {
            delete saved.nextAttempt;
            if (stopping && !saved.pending) {
                finish();
                if (
                    !disconnect &&
                    sameOwner &&
                    saved.sealed &&
                    job.approved &&
                    now - (saved.lastCheck ?? 0) >= (launch ? 900_000 : 86_400_000)
                ) {
                    const token = await access();
                    const live = await read(email, token, request);
                    current();
                    if (memberMap(settings)?.get(email)?.oid === oid) archive(live);
                }
                return;
            }
            // Never act on an account recycled under another Entra identity.
            if (
                reassigned ||
                (roster && [...roster.values()].some((m) => m.oid === oid) && !sameOwner)
            ) {
                report('conflict', 'Změnila se identita schránky. Obnovu musí prověřit správce.');
                return;
            }
            if (!stopping && !sameOwner) return;
            if (!saved.sealed && !launch) {
                if (saved.state !== 'connecting' && saved.state !== 'restoring')
                    report(
                        stopping ? 'restoring' : 'connecting',
                        saved.reason === authentication ? authentication : awaiting,
                    );
                return;
            }
            if (stopping && saved.pending) {
                if (!saved.prepared) throw conflict();
                const original = originalByDigest(owner, baseline);
                const prepared = originalByDigest(owner, saved.prepared);
                const accessToken = await access();
                function restoreGuard() {
                    const currentMembers = memberMap(settings);
                    if (currentMembers?.has(email) && currentMembers.get(email)?.oid !== oid)
                        throw conflict();
                    current();
                    saved.uncertain = true;
                    report('restoring');
                }
                report('restoring');
                const result = await change(
                    email,
                    accessToken,
                    original,
                    prepared,
                    false,
                    request,
                    restoreGuard,
                    variant,
                    !saved.uncertain,
                );
                archive(result);
                saved.pending = false;
                saved.uncertain = false;
                finish();
                return;
            }
            // Install a separately approved personal base before requesting PF.
            // Archive the actual read-back so expiry needs neither a draft nor
            // write access to the original signature.
            const recheckLogo =
                saved.failedBaseline === baseline &&
                !!saved.logo &&
                !saved.logo.prepared &&
                !saved.uncertain &&
                (launch || now - (saved.lastCheck ?? 0) >= 300_000);
            if (
                !stopping &&
                !activate &&
                !saved.logo?.installed &&
                !saved.copyStarted &&
                !saved.prepared &&
                !saved.pending &&
                saved.exchange === 'none' &&
                (!saved.failedBaseline || recheckLogo)
            ) {
                const approved = logoApproval(settings, job);
                if (approved) {
                    const original = originalByDigest(owner, baseline);
                    const { plan, target } = logoPlan(settings, job, original);
                    if (target !== approved || (saved.logo && saved.logo.target !== target))
                        throw conflict();
                    function guardLogo() {
                        const latest = current();
                        if (
                            !ongoing(settings, latest) ||
                            latest.enabled ||
                            memberMap(settings)?.get(email)?.oid !== oid ||
                            logoApproval(settings, job) !== target
                        )
                            throw conflict();
                    }
                    guardLogo();
                    const token = await access();
                    guardLogo();
                    if (!saved.logo) {
                        const live = await read(email, token, request);
                        guardLogo();
                        if (!isDeepStrictEqual(live, original)) {
                            archive(live);
                            throw conflict();
                        }
                        saved.logo = { target };
                        report('preparing');
                    }
                    try {
                        if (recheckLogo) {
                            // Never recreate a missing or edited copy after a conflict.
                            const live = await read(email, token, request);
                            await verifyStoredLogoCopy(email, token, original, plan, live, request);
                            guardLogo();
                            saved.logo.prepared = archive(live);
                            delete saved.failedBaseline;
                            report('preparing');
                            return;
                        }
                        if (!saved.logo.prepared) {
                            const copy = await prepareLogoCopy(
                                email,
                                token,
                                original,
                                plan,
                                request,
                                guardLogo,
                            );
                            saved.logo.prepared = archive(copy);
                            report('preparing');
                        }
                        const prepared = originalByDigest(owner, saved.logo.prepared);
                        const result = await activateLogoCopy(
                            email,
                            token,
                            original,
                            plan,
                            prepared,
                            request,
                            guardLogo,
                        );
                        saved.logo.installed = archive(result);
                        report('approved');
                    } catch (error) {
                        if (error instanceof PfWriteError && error.message === 'conflict') {
                            const actual = await read(email, token, request);
                            if (memberMap(settings)?.get(email)?.oid === oid) archive(actual);
                        }
                        throw error;
                    }
                    return;
                }
            }
            const needsReview = saved.failedBaseline === baseline;
            const recheckCopy =
                needsReview &&
                saved.copyStarted &&
                !saved.prepared &&
                !saved.pending &&
                !saved.uncertain &&
                saved.exchange === 'none' &&
                job.verified &&
                ((job.intent === 'prepare' && !activate) ||
                    (job.intent === 'start' && email !== PILOT_EMAIL && activate));
            if (
                needsReview &&
                (saved.prepared ||
                    (!launch && (!recheckCopy || now - (saved.lastCheck ?? 0) < 300_000)))
            )
                return;
            if (saved.pending && !saved.uncertain) {
                const result = exception('exclude');
                if (result !== saved.exchange) {
                    saved.exchange = result;
                    report(
                        saved.state,
                        result === 'ready'
                            ? undefined
                            : 'Výjimka Exchange čeká na opětovné ověření. Hrozí dvojí PF.',
                    );
                }
            }
            if (
                !wantsCopy ||
                needsReview ||
                (saved.pending && !saved.uncertain) ||
                (saved.prepared && !activate)
            ) {
                // Even after the first connection verify the managed defaults on a
                // subsequent Office launch. A manual edit must never be repaired silently.
                if (
                    !needsReview &&
                    saved.state !== 'error' &&
                    saved.sealed &&
                    now - (saved.lastCheck ?? 0) < (launch ? 900_000 : 86_400_000)
                )
                    return;
                const token = await access();
                const live = await read(email, token, request);
                current();
                if (memberMap(settings)?.get(email)?.oid !== oid) return;
                const hash = archive(live);
                if (recheckCopy) {
                    // Compare against the originally approved snapshot, never a new
                    // baseline inferred from the possibly conflicting mailbox.
                    const original = originalByDigest(owner, baseline);
                    await verifyStoredCopies(email, token, original, live, request, variant);
                    if (selected(current(), job) !== activate) return;
                    beforeWrite();
                    saved.prepared = hash;
                    delete saved.failedBaseline;
                    report('prepared');
                    return;
                }
                if (needsReview || (!saved.prepared && job.verified && hash !== baseline)) {
                    saved.failedBaseline = baseline;
                    report('conflict', changed);
                    return;
                }
                if (saved.prepared) {
                    const prepared = originalByDigest(owner, saved.prepared);
                    const plan = groupPlan(originalByDigest(owner, baseline), variant);
                    const expected = saved.pending
                        ? {
                              ...prepared,
                              newMessage: plan.newMessage,
                              replyAndForward: plan.replyAndForward,
                          }
                        : prepared;
                    if (!isDeepStrictEqual(live, expected)) throw conflict();
                }
                report(
                    saved.pending ? 'active' : saved.prepared ? 'prepared' : 'approved',
                    saved.pending && saved.exchange !== 'ready' ? checkExchange : undefined,
                );
                return;
            }
            const original = originalByDigest(owner, baseline);
            if (
                email === PILOT_EMAIL &&
                (original.newMessage !== 'OM' || original.replyAndForward !== 'OM')
            )
                throw conflict();
            beforeWrite();
            let token: string | undefined;
            if (!saved.prepared) {
                token = await access();
                beforeWrite();
                // Refresh the preview when a staff member edited their source since
                // approval. Never let a scheduled job overwrite an unreviewed version.
                if (saved.state !== 'preparing' && !saved.copyStarted) {
                    const live = await read(email, token, request);
                    beforeWrite();
                    if (!isDeepStrictEqual(live, original)) {
                        archive(live);
                        throw conflict();
                    }
                }
                saved.copyStarted = true;
                report('preparing');
                const copies = await prepare(email, token, original, request, beforeWrite, variant);
                saved.prepared = archive(copies);
                report('prepared');
            }
            if (!activate) return;
            beforeWrite();
            const prepared = originalByDigest(owner, saved.prepared);
            if (saved.exchange === 'none') {
                // A separately reviewed copy can be several days old. Confirm
                // access and content before removing the transport fallback.
                if (!token) {
                    token = await access();
                    const live = await read(email, token, request);
                    beforeWrite();
                    if (!isDeepStrictEqual(live, prepared)) {
                        archive(live);
                        throw conflict();
                    }
                }
                // Persist intent before submitting the request. A crash must not
                // orphan an exclusion or abandon a partly activated mailbox.
                saved.exchange = 'waiting';
                report('exchange', checkExchange);
            }
            saved.exchange = exception('exclude');
            if (saved.exchange !== 'ready') {
                report(
                    'exchange',
                    saved.exchange === 'error'
                        ? 'Výjimku Exchange se nepodařilo ověřit.'
                        : checkExchange,
                );
                return;
            }
            token ??= await access();
            beforeWrite();
            if (saved.pending && saved.uncertain) {
                const live = await read(email, token, request);
                const plan = groupPlan(original, variant);
                if (!isDeepStrictEqual(live.signatures, prepared.signatures)) throw conflict();
                if (
                    live.newMessage === plan.newMessage &&
                    live.replyAndForward === plan.replyAndForward
                ) {
                    archive(live);
                    saved.uncertain = false;
                    report('active');
                    return;
                }
                // Restore a partial PATCH before safely retrying both choices.
                await change(
                    email,
                    token,
                    original,
                    prepared,
                    false,
                    request,
                    beforeWrite,
                    variant,
                );
                saved.pending = false;
                saved.uncertain = false;
            }
            function guard() {
                beforeWrite();
                if (exception('exclude') !== 'ready') throw new Error('Exchange not verified');
                saved.pending = true;
                saved.uncertain = true;
                if (email === PILOT_EMAIL) saved.migrated = true;
                report('activating');
            }
            const result = await change(
                email,
                token,
                original,
                prepared,
                true,
                request,
                guard,
                variant,
            );
            saved.pending = true;
            saved.uncertain = false;
            if (email === PILOT_EMAIL) saved.migrated = true;
            archive(result);
            report('active');
        } catch (error) {
            if (
                error instanceof PfWriteError &&
                error.message === 'conflict' &&
                (!saved.uncertain || previouslyActive)
            ) {
                saved.failedBaseline = baseline;
                report('conflict', changed);
            } else {
                saved.nextAttempt = clock() + 60_000;
                report(
                    stopping && previouslyActive ? 'restoring' : 'error',
                    auth ? authentication : unavailable,
                );
            }
        } finally {
            busy.delete(id);
        }
    }

    async function run(launch?: Launch) {
        const control = readControl(settings);
        if (launch) {
            const item = control.jobs.find((j) => j.oid === launch.oid && j.email === launch.email);
            if (
                !item?.approved ||
                !permitted(settings, item) ||
                memberMap(settings)?.get(item.email)?.oid !== item.oid
            )
                return false;
            const receipt = readReceipt(settings, item);
            if (
                receipt.state === 'disconnected' ||
                (!receipt.sealed &&
                    !receipt.pending &&
                    (item.intent === 'stop' || !ongoing(settings, control)))
            )
                return false;
            await processJob(item, launch);
            return true;
        }
        const queue = control.jobs.slice();
        async function consume() {
            while (queue.length) {
                const item = queue.shift();
                if (item)
                    try {
                        await processJob(item);
                    } catch {
                        console.error('Group PF job unavailable');
                    }
            }
        }
        await Promise.all(Array.from({ length: Math.min(3, queue.length) }, consume));
        return false;
    }
    return { run };
}

export function monitorGroup(worker: ReturnType<typeof groupWorker>) {
    let timer: NodeJS.Timeout | undefined;
    let stopped = false;
    async function check() {
        try {
            await worker.run();
        } catch {
            console.error('Group PF monitor unavailable');
        }
        if (stopped) return;
        const remaining = end - Date.now();
        timer = setTimeout(
            () => void check(),
            remaining > 0 ? Math.min(15_000, remaining) : 15_000,
        );
        timer.unref();
    }
    void check();
    return () => {
        stopped = true;
        clearTimeout(timer);
    };
}
