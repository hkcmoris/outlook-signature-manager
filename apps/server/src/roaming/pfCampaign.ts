import { randomUUID } from 'node:crypto';
import { existsSync, readFileSync, renameSync, rmSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { LUCIE_EMAIL, PF_END, PF_URL, type RoamingStatus } from '@outlook-signature-manager/shared';
import { groupMembers } from '../signatures/directory.js';
import { Problem } from '../signatures/html.js';
import { digest, hasOriginal, readArchive, recordAttempt } from './archive.js';
import type { CampaignExchange } from './obo.js';
import { readLucie, type RoamingData } from './ows.js';
import { PfWriteError, switchDefaults, verifySavedCopy } from './pfWriter.js';

const personal = 'MTZ podpis';
const campaign = 'MTZ podpis PF 2027';
const end = Date.parse(PF_END);
const cutoff = Date.parse('2027-01-10T23:00:00Z'); // 11 January 00:00 Prague
const hash = /^[a-f0-9]{64}$/;
type Status = NonNullable<RoamingStatus['pfCampaign']>;
type Job = { id: string; oid: string; baseline: string; stop: boolean };
type Receipt = {
    id: string;
    state:
        | 'queued'
        | 'activating'
        | 'active'
        | 'restoring'
        | 'restored'
        | 'cancelled'
        | 'conflict'
        | 'error';
    reason?: 'auth' | 'retry' | 'manual' | 'membership';
    sealed?: string;
    retryAt?: number;
    // A crash during activation can leave just one of the two defaults changed.
    uncertain?: boolean;
};

export interface CampaignServices {
    exchange: () => CampaignExchange;
    read?: typeof readLucie;
    switch?: typeof switchDefaults;
}

function replace(path: string, value: Job | Receipt) {
    const temp = path + '.tmp';
    try {
        writeFileSync(temp, JSON.stringify(value), { mode: 0o600, flush: true });
        renameSync(temp, path);
    } finally {
        rmSync(temp, { force: true });
    }
}

function ensure(condition: unknown): asserts condition {
    if (!condition) throw new PfWriteError('conflict');
}

// The admin service alone writes commands in the roster folder. Only the add-in
// service writes receipts and can decrypt the credential. Neither file contains HTML.
export function pfCampaign(
    directory: string,
    roster: string,
    campaignActive: () => boolean,
    env: NodeJS.ProcessEnv = process.env,
    clock = Date.now,
) {
    const oid = env.ROAMING_LUCIE_OID;
    if (
        env.ROAMING_LUCIE_CAMPAIGN !== 'true' ||
        !oid ||
        oid === env.ADDIN_PILOT_OID ||
        oid === env.ADDIN_PROBE_OID
    )
        return;
    const owner = { directory, oid, email: LUCIE_EMAIL };
    const after = Date.parse(env.ROAMING_LUCIE_EXCHANGE_AFTER ?? '');
    const cleared = env.ROAMING_LUCIE_EXCHANGE_AFTER?.endsWith('Z') && after < end;
    const request = join(roster, 'lucie-pf-2027.json');
    const receipt = join(directory, 'lucie-pf-2027.json');
    const member = () => groupMembers(roster, clock())?.get(LUCIE_EMAIL)?.oid === oid;
    const ongoing = () => clock() < end && campaignActive();
    const available = () => !!cleared && clock() >= after && ongoing() && member();
    const summary = { offline: true, endsAt: PF_END };
    let busy = false;

    function command() {
        if (!existsSync(request)) return;
        const job = JSON.parse(readFileSync(request, 'utf8')) as Job;
        ensure(
            job.oid === oid &&
                typeof job.stop === 'boolean' &&
                hash.test(job.baseline) &&
                /^[a-f0-9-]{36}$/.test(job.id),
        );
        return job;
    }
    function result(job: Job): Receipt {
        if (existsSync(receipt)) {
            const saved = JSON.parse(readFileSync(receipt, 'utf8')) as Receipt;
            if (saved.id === job.id) return saved;
        }
        return { id: job.id, state: 'queued' };
    }
    function status(): Status | undefined {
        if (!member()) return;
        try {
            const job = command();
            const delay =
                cleared && after > clock() ? { exchangeAfter: new Date(after).toISOString() } : {};
            if (job) {
                // Return only public fields. The encrypted token never goes to the browser.
                const { state, reason } = result(job);
                const stopping =
                    (job.stop || !ongoing()) && ['queued', 'activating', 'active'].includes(state);
                return {
                    ...summary,
                    ...delay,
                    state: stopping ? 'restoring' : state,
                    reason,
                    baseline: job.baseline,
                    canRestart:
                        (state === 'restored' || state === 'cancelled') && !!cleared && ongoing(),
                };
            }
            if (!ongoing()) return { ...summary, state: 'ended' };
            if (!cleared) return { ...summary, state: 'blocked', reason: 'exchange' };
            return { ...summary, ...delay, state: 'ready' };
        } catch {
            return { ...summary, state: 'error', reason: 'manual' };
        }
    }

    function start(baseline: string) {
        const view = status();
        if (!view || (view.state !== 'ready' && !view.canRestart) || !hash.test(baseline))
            throw new Problem(409, 'Změnu výchozího podpisu nelze spustit. Obnovte přehled.');
        const archive = readArchive(owner);
        const snapshot = archive.snapshot;
        if (
            archive.state !== 'ok' ||
            snapshot?.digest !== baseline ||
            snapshot.newMessage !== personal ||
            snapshot.replyAndForward !== personal ||
            snapshot.signatures.length !== 4 ||
            !snapshot.signatures.some((s) => s.name === personal && s.preview) ||
            !snapshot.signatures.some(
                (s) => s.name === campaign && s.preview.includes(`<img src="${PF_URL}"`),
            )
        )
            throw new Problem(409, 'Ověřte aktuální zálohu podpisů a obě výchozí volby.');
        replace(request, { id: randomUUID(), oid: owner.oid, baseline, stop: false });
    }
    function restore(baseline: string) {
        const job = command();
        if (
            !member() ||
            !job ||
            job.stop ||
            job.baseline !== baseline ||
            !['queued', 'activating', 'active'].includes(result(job).state)
        )
            throw new Problem(409, 'Požadavek na obnovu už není aktuální. Obnovte přehled.');
        replace(request, { ...job, stop: true });
    }
    function save(data: RoamingData) {
        const now = new Date(clock()).toISOString();
        recordAttempt(owner, now, now, { state: 'ok', data });
    }
    // Defaults are the only mutable values. Match every original byte, including
    // the saved PF copy, against the snapshot selected by the administrator.
    function verify(job: Job, data: RoamingData, expected: 'personal' | 'campaign' | 'either') {
        const original = { ...data, newMessage: personal, replyAndForward: personal };
        ensure(
            digest(owner.oid, LUCIE_EMAIL, JSON.stringify(original)) === job.baseline &&
                hasOriginal(owner, original) &&
                hasOriginal(owner, {
                    ...original,
                    signatures: original.signatures.filter((s) => s.name !== campaign),
                }),
        );
        verifySavedCopy(data);
        ensure(
            [data.newMessage, data.replyAndForward].every(
                (v) =>
                    (expected !== 'campaign' && v === personal) ||
                    (expected !== 'personal' && v === campaign),
            ),
        );
    }

    async function run(
        services: CampaignServices,
        launch?: { assertion: string; oid: string; email: string },
    ): Promise<boolean> {
        if (
            launch &&
            (launch.email !== LUCIE_EMAIL || launch.oid !== oid || !launch.assertion || !member())
        )
            return false;
        if (busy) return true;
        // The worker is the sole writer here. Purge any abandoned temporary
        // file after a crash, even if the command has since been removed.
        if (existsSync(receipt + '.tmp')) rmSync(receipt + '.tmp', { force: true });
        if (clock() >= cutoff && existsSync(receipt)) {
            const last = JSON.parse(readFileSync(receipt, 'utf8')) as Receipt;
            if (last.sealed) {
                replace(receipt, { id: last.id, state: 'error', reason: 'manual' });
                return true;
            }
        }
        const job = command();
        if (!job) return false;
        const previous = result(job);
        if (!['queued', 'activating', 'active', 'restoring'].includes(previous.state)) return false;
        if (!launch && previous.retryAt && clock() < previous.retryAt) return false;
        const report = (value: Omit<Receipt, 'id'>) => replace(receipt, { id: job.id, ...value });
        const context = JSON.stringify([LUCIE_EMAIL, oid, job.id, job.baseline, PF_END]);
        const read = services.read ?? readLucie;
        const change = services.switch ?? switchDefaults;
        const stopped = () => {
            const current = command();
            return (
                !current ||
                current.id !== job.id ||
                current.baseline !== job.baseline ||
                current.stop ||
                !ongoing()
            );
        };
        if (previous.state === 'queued') {
            if (stopped()) {
                report({ state: 'cancelled' });
                return true;
            }
            if (!launch || !available()) return false;
        } else if (previous.state === 'active' && !stopped() && cleared) {
            return false;
        }
        busy = true;
        let sealed = previous.sealed;
        let uncertain = previous.uncertain ?? previous.state === 'activating';
        const pending = (reason: Receipt['reason']) => {
            if (clock() >= cutoff) report({ state: 'error', reason: 'manual' });
            else
                report({
                    state: 'restoring',
                    reason,
                    sealed,
                    uncertain,
                    retryAt:
                        clock() +
                        (reason === 'auth' ? 300_000 : previous.state === 'restoring' ? 60_000 : 0),
                });
        };
        let auth = true;
        try {
            if (clock() >= cutoff || !member()) {
                pending('membership');
                return true;
            }
            const exchange = services.exchange();
            if (previous.state === 'queued' && launch) {
                // A short-lived access token alone must never activate the campaign.
                // Exercise both encryption and an actual renewal before the first PATCH.
                const initial = await exchange.start(launch.assertion);
                const encrypted = exchange.seal(initial.refresh, context);
                const tokens = await exchange.renew(exchange.unseal(encrypted, context));
                auth = false;
                const current = await read(tokens.access);
                verify(job, current, 'personal');
                const guard = () => {
                    ensure(available() && !stopped());
                    const archive = readArchive(owner);
                    ensure(archive.state === 'ok' && archive.snapshot?.digest === job.baseline);
                    // Persist the recovery credential only immediately before PATCH.
                    // On restart an uncertain activation is rolled back.
                    report({ state: 'activating', sealed });
                    uncertain = true;
                };
                if (stopped()) {
                    report({ state: 'cancelled' });
                    return true;
                }
                sealed = exchange.seal(tokens.refresh, context);
                const active = await change(tokens.access, current, true, fetch, guard);
                verify(job, active, 'campaign');
                save(active);
                if (!stopped()) {
                    report({ state: 'active', sealed });
                    return true;
                }
            }

            // Re-read and compare before every restore, including after a lost response.
            // A fresh launch may recover a revoked delegation without retaining another credential.
            if (!member() || clock() >= cutoff) {
                pending('membership');
                return true;
            }
            auth = true;
            let access: string;
            if (launch && previous.reason === 'auth') {
                access = (await exchange.start(launch.assertion)).access;
            } else {
                if (!sealed) throw new Error('Missing credential');
                const tokens = await exchange.renew(exchange.unseal(sealed, context));
                sealed = exchange.seal(tokens.refresh, context);
                access = tokens.access;
            }
            auth = false;
            if (clock() >= cutoff) {
                pending('manual');
                return true;
            }
            report({ state: 'restoring', sealed, uncertain });
            const current = await read(access);
            if (current.newMessage === personal && current.replyAndForward === personal) {
                verify(job, current, 'personal');
                save(current);
            } else {
                verify(job, current, uncertain ? 'either' : 'campaign');
                // A partial restore can be safely completed on the next attempt.
                const guard = () => {
                    if (!member() || clock() >= cutoff) throw new Error('Unavailable');
                    uncertain = true;
                    report({ state: 'restoring', sealed, uncertain });
                };
                const restored = await change(access, current, false, fetch, guard);
                verify(job, restored, 'personal');
                save(restored);
            }
            report({ state: 'restored' });
        } catch (error) {
            const conflict = error instanceof PfWriteError && error.message === 'conflict';
            if (previous.state === 'queued' && uncertain) {
                // Even a conflict returned after PATCH can be a partially applied write.
                pending('retry');
            } else if (previous.state === 'queued' && stopped()) {
                report({ state: 'cancelled' });
            } else if (conflict) {
                report({ state: 'conflict' });
            } else if (previous.state === 'queued') {
                report({ state: 'queued', reason: auth ? 'auth' : 'retry' });
            } else {
                pending(auth ? 'auth' : 'retry');
            }
        } finally {
            busy = false;
        }
        return true;
    }
    const authorizedReader = (id: string) => id === oid && clock() < cutoff && member();
    return { status, start, restore, run, authorizedReader };
}
