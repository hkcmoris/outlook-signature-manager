import { existsSync, readFileSync, renameSync, writeFileSync, realpathSync, rmSync } from 'node:fs';
import { join, isAbsolute, relative, sep } from 'node:path';
import { fileURLToPath } from 'node:url';
import {
    FORMS_EMAIL,
    LUCIE_EMAIL,
    PILOT_EMAIL,
    PF_END,
    type GroupPfRow,
} from '@outlook-signature-manager/shared';
import { groupMembers } from '../signatures/directory.js';
import { getBooleanEnv, getRequiredEnv } from '../config/env.js';

export const end = Date.parse(PF_END);
export interface Settings {
    directory: string;
    roster: string;
    clock: () => number;
    active: () => boolean;
    pilotOid: string;
    slovakOid: string;
}

export type Member = { oid: string; email: string };
export type Job = Member & {
    id: string;
    name: string;
    variant: 'sk' | 'cz';
    baseline: string;
    approved: boolean;
    verified: boolean;
    intent: 'none' | 'prepare' | 'start' | 'stop' | 'disconnect';
};
export type Control = { revision: number; enabled: boolean; stopped: boolean; jobs: Job[] };

// ACLs separate the admin's requested actions from the add-in's private receipts.
export interface Receipt {
    id: string;
    state: GroupPfRow['state'];
    exchange: GroupPfRow['exchange'];
    sealed?: string;
    // Independent of PF. A new approved baseline can only follow a verified install.
    logo?: { target: string; prepared?: string; installed?: string };
    prepared?: string;
    copyStarted?: boolean;
    // Durable before issuing a PATCH, including the case of an uncertain network response.
    pending?: boolean;
    uncertain?: boolean;
    failedBaseline?: string;
    migrated?: boolean;
    departed?: boolean;
    reason?: string;
    nextAttempt?: number;
    lastCheck?: number;
}

export function variant(email: string): Job['variant'] {
    return email === 'michal.casnocha@hagemann.sk' ? 'sk' : 'cz';
}

const uuid = /^[a-f\d]{8}-(?:[a-f\d]{4}-){3}[a-f\d]{12}$/;
export function groupSettings(
    directory: string,
    roster: string,
    active: () => boolean,
): Settings | undefined {
    if (!getBooleanEnv('ROAMING_GROUP_PF_ENABLED')) return;
    const pilotOid = getRequiredEnv('ADDIN_PILOT_OID');
    const slovakOid = getRequiredEnv('ROAMING_GROUP_SK_OID');
    if (!uuid.test(pilotOid) || !uuid.test(slovakOid) || pilotOid === slovakOid)
        throw new Error('Invalid group identities');
    return { directory, roster, active, pilotOid, slovakOid, clock: Date.now };
}
export function permitted(settings: Settings, { email, oid }: Member) {
    return (
        uuid.test(oid) &&
        ![LUCIE_EMAIL, FORMS_EMAIL].includes(email) &&
        /^(?=.{1,64}@)[a-z0-9_'-]+(?:\.[a-z0-9_'-]+)*@hagemann\.(?:cz|sk)$/.test(email) &&
        (email === PILOT_EMAIL) === (oid === settings.pilotOid) &&
        (variant(email) === 'sk') === (oid === settings.slovakOid)
    );
}

export function memberMap(settings: Settings) {
    return groupMembers(settings.roster, settings.clock());
}

export function ongoing(settings: Settings, control: Control) {
    return !control.stopped && settings.clock() < end && settings.active();
}

function location(folder: string, name: string) {
    const root = fileURLToPath(new URL('../../../../', import.meta.url));
    const path = relative(realpathSync(root), realpathSync(folder));
    if (!isAbsolute(folder) || (!isAbsolute(path) && !path.startsWith('..' + sep)))
        throw new Error('PF data directory must be outside the repository');
    return join(folder, name);
}

function write(file: string, value: Control | Receipt) {
    // Each directory has exactly one writer. Replace an interrupted staging
    // file on the next save, including when disconnecting a mailbox.
    const temp = file + '.tmp';
    try {
        writeFileSync(temp, JSON.stringify(value), { mode: 0o600, flush: true });
        renameSync(temp, file);
    } finally {
        rmSync(temp, { force: true });
    }
}

const commands = 'group-pf-2027.json';
export function readControl({ roster }: Settings): Control {
    const file = location(roster, commands);
    if (!existsSync(file)) return { revision: 0, enabled: false, stopped: false, jobs: [] };
    const control = JSON.parse(readFileSync(file, 'utf8')) as Control;
    if (
        !Number.isSafeInteger(control.revision) ||
        typeof control.enabled !== 'boolean' ||
        typeof control.stopped !== 'boolean' ||
        !Array.isArray(control.jobs) ||
        new Set(control.jobs.map((j) => j.email)).size !== control.jobs.length ||
        !control.jobs.every(
            (j) =>
                uuid.test(j.id) &&
                uuid.test(j.oid) &&
                /^[a-f0-9]{64}$/.test(j.baseline) &&
                j.variant === variant(j.email) &&
                typeof j.approved === 'boolean' &&
                typeof j.verified === 'boolean' &&
                ['none', 'prepare', 'start', 'stop', 'disconnect'].includes(j.intent),
        )
    )
        throw new Error('Invalid group control');
    return control;
}

export function saveControl({ roster }: Settings, control: Control) {
    write(location(roster, commands), { ...control, revision: control.revision + 1 });
}

export function readReceipt(settings: Settings, job: Job): Receipt {
    const file = location(settings.directory, 'pf-' + job.id + '.json');
    if (!existsSync(file)) return { id: job.id, state: 'approved', exchange: 'none' };
    const receipt = JSON.parse(readFileSync(file, 'utf8')) as Receipt;
    if (receipt.id !== job.id) throw new Error('Wrong PF receipt');
    return receipt;
}

export function saveReceipt(settings: Settings, receipt: Receipt) {
    if (!uuid.test(receipt.id)) throw new Error('Invalid job');
    write(location(settings.directory, 'pf-' + receipt.id + '.json'), receipt);
}

export function selected(control: Control, job: Job) {
    return (
        job.intent === 'start' ||
        (control.enabled &&
            job.email !== PILOT_EMAIL &&
            !['stop', 'disconnect'].includes(job.intent))
    );
}

export function ownsPilot(settings: Settings) {
    // Restoration is to OM. Do not resume the old version 3 add-in after the campaign.
    try {
        const job = readControl(settings).jobs.find((j) => j.email === PILOT_EMAIL);
        return !!job && !!readReceipt(settings, job).migrated;
    } catch {
        return true;
    }
}
