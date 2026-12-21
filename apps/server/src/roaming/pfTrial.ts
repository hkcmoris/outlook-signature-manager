import { existsSync, readFileSync, renameSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { isDeepStrictEqual } from 'node:util';
import { setTimeout as delay } from 'node:timers/promises';
import { LUCIE_EMAIL, PF_END, type RoamingStatus } from '@outlook-signature-manager/shared';
import { groupMembers } from '../signatures/directory.js';
import { Problem } from '../signatures/html.js';
import { digest, hasOriginal, readArchive, recordAttempt } from './archive.js';
import { readLucie, type RoamingData } from './ows.js';
import { PfWriteError, saveCopy, switchDefaults } from './pfWriter.js';

type Status = NonNullable<RoamingStatus['pfTrial']>;
const personal = 'MTZ podpis';
const campaign = 'MTZ podpis PF 2027';
const duration = 180_000;
const maxWait = 10 * 60_000;

export interface TrialServices {
    exchange: (assertion: string) => Promise<string>;
    campaignActive: () => boolean;
    read?: typeof readLucie;
    copy?: typeof saveCopy;
    switch?: typeof switchDefaults;
    sleep?: (ms: number) => Promise<void>;
}

// The effective permission is limited to one mailbox by Entra as well as by these checks.
// The admin worker can create a single request, but cannot edit the archive or the receipt.
// A new window requires an operator to explicitly reconfigure both services.
export function pfTrial(
    directory: string,
    roster: string,
    env: NodeJS.ProcessEnv = process.env,
    clock = Date.now,
) {
    const until = Date.parse(env.ROAMING_PF_TRIAL_UNTIL ?? '');
    const oid = env.ROAMING_LUCIE_OID;
    if (
        !oid ||
        !Number.isFinite(until) ||
        until > Date.parse(PF_END) ||
        until > clock() + 60 * 60_000
    )
        return;
    const owner = { directory, oid, email: LUCIE_EMAIL };
    const request = join(roster, 'pf-request-' + until + '.json');
    const receipt = join(directory, 'pf-result-' + until + '.json');
    const member = () => groupMembers(roster, clock())?.get(LUCIE_EMAIL)?.oid === oid;
    const open = () => clock() + duration + 60_000 < until && member();
    function command() {
        const job = JSON.parse(readFileSync(request, 'utf8')) as {
            oid: string;
            digest: string;
            created: number;
        };
        if (
            job.oid !== oid ||
            !/^[a-f0-9]{64}$/.test(job.digest) ||
            !Number.isSafeInteger(job.created) ||
            job.created > clock() ||
            clock() - job.created >= maxWait
        )
            throw new PfWriteError('expired');
        return job;
    }
    function status(): Status | undefined {
        if (!member()) return;
        try {
            if (existsSync(receipt)) return JSON.parse(readFileSync(receipt, 'utf8')) as Status;
            if (existsSync(request)) {
                if (!open()) return { state: 'error', reason: 'expired' };
                command();
                return { state: 'queued' };
            }
            if (open()) return { state: 'ready' };
        } catch {
            return { state: 'error', reason: 'unavailable' };
        }
    }
    function queue(hash: string) {
        const current = readArchive(owner);
        if (
            status()?.state !== 'ready' ||
            current.state !== 'ok' ||
            current.snapshot?.digest !== hash ||
            current.snapshot.newMessage !== personal ||
            current.snapshot.replyAndForward !== personal ||
            current.snapshot.signatures.filter((s) => s.name !== campaign).length !== 3
        )
            throw new Problem(409, 'Před spuštěním ověřte aktuální zálohu a výchozí podpisy.');
        writeFileSync(request, JSON.stringify({ oid, digest: hash, created: clock() }), {
            flag: 'wx',
            mode: 0o600,
        });
    }
    function report(value: Status) {
        writeFileSync(receipt + '.tmp', JSON.stringify(value), { mode: 0o600 });
        renameSync(receipt + '.tmp', receipt);
    }
    function snapshot(data: RoamingData) {
        const now = new Date(clock()).toISOString();
        recordAttempt(owner, now, now, { state: 'ok', data });
    }
    async function run(
        assertion: string,
        id: string,
        email: string,
        services: TrialServices,
    ): Promise<boolean> {
        if (
            email !== LUCIE_EMAIL ||
            id !== oid ||
            !existsSync(request) ||
            existsSync(receipt) ||
            !open()
        )
            return false;
        // Atomic claim. A crash or duplicate compose event cannot re-arm a write.
        writeFileSync(receipt, JSON.stringify({ state: 'running' }), { flag: 'wx', mode: 0o600 });
        const read = services.read ?? readLucie;
        const change = services.switch ?? switchDefaults;
        const pause = services.sleep ?? delay;
        try {
            const job = command();
            const check = () => {
                if (!open() || !services.campaignActive() || command().digest !== job.digest)
                    throw new PfWriteError('expired');
                const archive = readArchive(owner);
                if (archive.state !== 'ok' || archive.snapshot?.digest !== job.digest)
                    throw new PfWriteError('conflict');
            };
            check();
            const token = await services.exchange(assertion);
            check();
            const original = await read(token);
            if (digest(id, email, JSON.stringify(original)) !== job.digest)
                throw new PfWriteError('conflict');
            if (
                original.signatures.length === 4 &&
                !hasOriginal(owner, {
                    ...original,
                    signatures: original.signatures.filter((s) => s.name !== campaign),
                })
            )
                throw new PfWriteError('conflict');
            check();
            const copy = await (services.copy ?? saveCopy)(token, original);
            check();
            const restore = async () => {
                for (let attempt = 0; ; attempt++) {
                    try {
                        const now = await read(token);
                        if (
                            !isDeepStrictEqual(now.signatures, copy.signatures) ||
                            ![now.newMessage, now.replyAndForward].every(
                                (v) => v === personal || v === campaign,
                            )
                        )
                            throw new PfWriteError('conflict');
                        const restored = await change(token, now, false);
                        if (!isDeepStrictEqual(restored, copy)) throw new PfWriteError('conflict');
                        snapshot(restored);
                        break;
                    } catch (error) {
                        if (
                            attempt >= 2 ||
                            (error instanceof PfWriteError && error.message === 'conflict')
                        )
                            throw error;
                        await pause(2000);
                    }
                }
            };
            // The token stays in this call only. Always attempt restoration, even if
            // Outlook applied only one default or the activation response was lost.
            try {
                const active = await change(token, copy, true);
                const deadline = clock() + duration;
                snapshot(active);
                report({ state: 'active', restoreAt: new Date(deadline).toISOString() });
                while (clock() < deadline && services.campaignActive() && member()) {
                    await pause(Math.min(5000, deadline - clock()));
                }
            } finally {
                await restore();
            }
            report({ state: 'restored' });
        } catch (error) {
            const reason =
                error instanceof PfWriteError
                    ? error.message
                    : error instanceof Error && /^AADSTS\d{5,7}$/.test(error.message)
                      ? error.message
                      : 'unavailable';
            report({ state: reason === 'conflict' ? 'conflict' : 'error', reason });
        }
        return true;
    }
    return { status, queue, run };
}
