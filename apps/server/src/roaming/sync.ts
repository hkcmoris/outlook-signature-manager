import { LUCIE_EMAIL, PF_END } from '@outlook-signature-manager/shared';
import { getRequiredEnv } from '../config/env.js';
import { groupMembers } from '../signatures/directory.js';
import { claimTrial, recordAttempt, type Archive, type MailboxArchive } from './archive.js';
import {
    ConsentRequired,
    createCampaignExchange,
    createExchange,
    createLucieReader,
    createTrialExchange,
} from './obo.js';
import type { pfCampaign } from './pfCampaign.js';
import type { groupWorker } from './groupWorker.js';
import { pfTrial } from './pfTrial.js';
import { OutlookReadError, readLucie, readMember, readRoaming, type RoamingData } from './ows.js';

// Read the signing key only on a verified pilot launch. A missing key must not
// prevent the add-in service from starting or returning the published signature.
function config() {
    return {
        tenant: getRequiredEnv('ADDIN_TENANT_ID'),
        client: getRequiredEnv('ADDIN_CLIENT_ID'),
        certPath: getRequiredEnv('ROAMING_CERT_PATH'),
        keyPath: getRequiredEnv('ROAMING_KEY_PATH'),
    };
}
function delegatedToken(assertion: string): Promise<string> {
    return createExchange(config())(assertion);
}

export function roamingSync(
    archive: Archive,
    exchange = delegatedToken,
    read = archive.email === LUCIE_EMAIL ? readLucie : readRoaming,
    clock = Date.now,
): (assertion: string, oid: string) => Promise<void> {
    const once = archive.email === LUCIE_EMAIL;
    return mailboxSync(
        archive,
        exchange,
        read,
        clock,
        () => true,
        once ? () => claimTrial(archive, clock()) : undefined,
    );
}

type Launch = (assertion: string, oid: string) => Promise<void>;

// Read-only imports never request a renewable grant.
export function campaignServices() {
    return { exchange: () => createCampaignExchange(config()) };
}

export function monitorCampaign(campaign: NonNullable<ReturnType<typeof pfCampaign>>) {
    let timer: NodeJS.Timeout | undefined;
    let stopped = false;
    async function check() {
        try {
            await campaign.run(campaignServices());
        } catch {
            console.error('Roaming campaign unavailable');
        }
        if (stopped) return;
        const remaining = Date.parse(PF_END) - Date.now();
        timer = setTimeout(() => void check(), remaining > 0 ? Math.min(15000, remaining) : 15000);
        timer.unref();
    }
    void check();
    return () => {
        stopped = true;
        clearTimeout(timer);
    };
}

export function groupSync(
    directory: string,
    roster: string,
    exchange = delegatedToken,
    read = readMember,
    clock = Date.now,
    campaignActive?: () => boolean,
    campaign?: ReturnType<typeof pfCampaign>,
    worker?: ReturnType<typeof groupWorker>,
): (assertion: string, oid: string, email: string) => Promise<void> {
    const running = new Map<string, { oid: string; launch: Launch }>();
    const test = !campaign && campaignActive && pfTrial(directory, roster, process.env, clock);
    let testing = false;
    return async (assertion, oid, email) => {
        const members = groupMembers(roster, clock());
        if (!members || !oid || members.get(email)?.oid !== oid) return;
        if (worker && (await worker.run({ assertion, oid, email }))) return;
        if (campaign && email === LUCIE_EMAIL) {
            if (await campaign.run(campaignServices(), { assertion, oid, email })) return;
        }
        if (test && email === LUCIE_EMAIL) {
            if (testing) return;
            testing = true;
            try {
                if (
                    await test.run(assertion, oid, email, {
                        exchange: (user) => createTrialExchange(config())(user),
                        campaignActive,
                    })
                )
                    return;
            } finally {
                testing = false;
            }
        }
        for (const [address, entry] of running) {
            if (members.get(address)?.oid !== entry.oid) running.delete(address);
        }
        let entry = running.get(email);
        if (!entry) {
            const launch = mailboxSync(
                { directory, email, oid },
                (token) =>
                    campaign && email === LUCIE_EMAIL && campaign.authorizedReader(oid)
                        ? createLucieReader(config())(token)
                        : exchange(token),
                (token) => read(email, token),
                clock,
                () => groupMembers(roster, clock())?.get(email)?.oid === oid,
            );
            entry = { oid, launch };
            running.set(email, entry);
        }
        await entry.launch(assertion, oid);
    };
}

function mailboxSync(
    archive: MailboxArchive,
    exchange: typeof delegatedToken,
    read: (token: string) => Promise<RoamingData>,
    clock: () => number,
    authorized: () => boolean,
    once?: () => boolean,
): Launch {
    let busy = false;
    let next = 0;
    return async (assertion, oid) => {
        if (!oid || oid !== archive.oid || busy || clock() < next) return;
        if (once && !once()) return;
        busy = true;
        const attemptedAt = new Date(clock()).toISOString();
        let retry = 60_000;
        let stage = 'exchange';
        try {
            const token = await exchange(assertion);
            if (!authorized()) return;
            stage = 'outlook';
            const data = await read(token);
            if (!authorized()) return;
            stage = 'archive';
            recordAttempt(archive, attemptedAt, new Date(clock()).toISOString(), {
                state: 'ok',
                data,
            });
            retry = 15 * 60_000;
        } catch (error) {
            if (!authorized()) return;
            // Do not log, store or return an upstream error, response body or token.
            const reason =
                error instanceof Error && /^AADSTS\d{5,7}$/.test(error.message)
                    ? error.message
                    : stage === 'outlook' && error instanceof OutlookReadError
                      ? 'outlook-' + error.issue
                      : stage;
            try {
                recordAttempt(archive, attemptedAt, new Date(clock()).toISOString(), {
                    state: error instanceof ConsentRequired ? 'consent' : 'error',
                    reason,
                });
            } catch {
                console.error('Roaming archive unavailable');
            }
        } finally {
            next = once ? Infinity : clock() + retry;
            busy = false;
        }
    };
}
