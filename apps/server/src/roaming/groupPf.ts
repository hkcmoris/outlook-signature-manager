import { randomUUID } from 'node:crypto';
import {
    FORMS_EMAIL,
    LUCIE_EMAIL,
    PF_END,
    PILOT_EMAIL,
    type GroupPfCommand,
    type GroupPfDashboard,
    type GroupPfPreview,
    type GroupPfRow,
    type RoamingSnapshot,
    type RoamingStatus,
} from '@outlook-signature-manager/shared';
import { Problem, roamingPreview } from '../signatures/html.js';
import { groupReader, archivedVersion } from './archive.js';
import { groupPlan } from './groupWriter.js';
import { logoDraft } from './logoDraft.js';
import { PfWriteError } from './pfWriter.js';
import {
    memberMap,
    ongoing,
    permitted,
    readControl,
    readReceipt,
    saveControl,
    selected,
    variant,
    type Control,
    type Job,
    type Settings,
} from './groupJobs.js';
import type { RoamingData } from './ows.js';

export interface GroupPfAdmin {
    dashboard(): GroupPfDashboard;
    preview(hash: string): GroupPfPreview | undefined;
    command(body: unknown): void;
}

const operations = [
    'approve',
    'verify',
    'prepare',
    'start',
    'stop',
    'disconnect',
    'start-group',
    'stop-group',
];
function valid(value: unknown): value is GroupPfCommand {
    if (!value || typeof value !== 'object') return false;
    const { action, revision, operation, targets } = value as GroupPfCommand;
    return (
        Object.keys(value).length === 4 &&
        action === 'group-pf' &&
        Number.isSafeInteger(revision) &&
        operations.includes(operation) &&
        Array.isArray(targets) &&
        targets.length <= 500 &&
        operation.endsWith('-group') === (targets.length === 0) &&
        targets.every(
            (t) =>
                t &&
                typeof t === 'object' &&
                Object.keys(t).length === 2 &&
                typeof t.email === 'string' &&
                (t.digest === null ||
                    (typeof t.digest === 'string' && /^[a-f0-9]{64}$/.test(t.digest))),
        ) &&
        new Set(targets.map((t) => t.email)).size === targets.length
    );
}

function view(data: RoamingData, digest: string, createdAt: string): RoamingSnapshot {
    return {
        digest,
        createdAt,
        newMessage: data.newMessage,
        replyAndForward: data.replyAndForward,
        signatures: data.signatures.map((s) => ({
            name: s.name,
            text: s.text,
            preview: roamingPreview(s.html),
            formats: s.rtf ? ['htm', 'txt', 'rtf'] : ['htm', 'txt'],
        })),
    };
}

function reason(error: unknown) {
    if (error instanceof PfWriteError) {
        if (error.message === 'no-defaults') return 'Obě výchozí volby jsou vypnuté.';
        if (error.message === 'existing-pf') return 'Výchozí podpis již obsahuje PF.';
        if (error.message === 'copy-size')
            return 'Kopie by překročila limit podpisů nebo jejich velikosti.';
        if (error.message === 'conflict') return 'Kolize názvu nebo změněný obsah kopie.';
    }
    return 'Formát nelze bezpečně převést. Zkontrolujte podpis v Outlooku.';
}

function summary(
    settings: Settings,
    control: Control,
    email: string,
    name: string,
    oid: string,
    status: RoamingStatus | undefined,
    member: boolean,
    job?: Job,
): GroupPfRow {
    const receipt = job && readReceipt(settings, job);
    const latest = status?.detailDigest ?? null;
    const fixed = !!receipt?.prepared || receipt?.state === 'preparing';
    const current = fixed || !member ? (job?.baseline ?? null) : latest;
    const verified = !!job?.verified && job.baseline === current;
    const pilot = [LUCIE_EMAIL, FORMS_EMAIL].includes(email);
    const blocked = !permitted(settings, { email, oid });
    const { state: phase, reason: message } = receipt ?? {};
    const updated = !!job && !fixed && !!latest && latest !== job.baseline && member;
    function statusForRow(): GroupPfRow['state'] {
        if (pilot) return 'pilot';
        if (blocked) return 'error';
        if (updated && phase !== 'disconnected' && !receipt?.departed) return 'review';
        if (phase && phase !== 'approved') return phase;
        if (status?.state === 'consent' || status?.state === 'error') return 'error';
        if (!current) return 'waiting';
        return verified && job?.approved ? 'approved' : 'review';
    }

    function explanation() {
        if (pilot) return 'Samostatný pilot mimo skupinové přepínání.';
        if (blocked) return 'Zkontrolujte identitu schránky a přiřazení jazyka.';
        if (updated) return 'Originál se změnil. Znovu zkontrolujte náhled.';
        if (message) return message;
        if (status?.state === 'consent') return 'Chybí souhlas se čtením podpisů.';
        if (status?.state === 'error') return 'Poslední import se nezdařil.';
        if (!current) return 'Čeká na načtení z Outlooku.';
    }
    return {
        email,
        name,
        digest: current,
        member,
        migrated: receipt?.migrated,
        variant: variant(email),
        approved: !!job?.approved && phase !== 'disconnected',
        verified,
        connected: !!receipt?.sealed,
        selected: !!job && selected(control, job) && !control.stopped && !receipt?.departed,
        manualStop: job?.intent === 'stop',
        exchange: receipt?.exchange ?? 'none',
        state: statusForRow(),
        reason: explanation(),
    };
}

export function groupPfAdmin(settings: Settings): GroupPfAdmin {
    const reader = groupReader(settings.directory, settings.roster, settings.clock);
    function dashboard(): GroupPfDashboard {
        const control = readControl(settings);
        const members = memberMap(settings);
        const statuses = reader.list();
        const rows: GroupPfRow[] = [];
        for (const [email, { name, oid }] of members ?? []) {
            const job = control.jobs.find((j) => j.email === email);
            if (job && job.oid !== oid) continue; // Show the unresolved previous owner only.
            rows.push(summary(settings, control, email, name, oid, statuses.get(email), true, job));
        }
        for (const job of control.jobs) {
            if (members?.get(job.email)?.oid === job.oid) continue;
            rows.push(
                summary(settings, control, job.email, job.name, job.oid, undefined, false, job),
            );
        }
        return {
            revision: control.revision,
            enabled: control.enabled,
            ended: !ongoing(settings, control),
            stale: !members,
            endsAt: PF_END,
            rows,
        };
    }

    function campaignPreview(hash: string): GroupPfPreview | undefined {
        const row = dashboard().rows.find(
            (r) => r.member && r.digest === hash && r.state !== 'pilot',
        );
        if (!row) return;
        const oid = memberMap(settings)?.get(row.email)?.oid;
        if (!oid || !permitted(settings, { email: row.email, oid })) return;
        const owner = { directory: settings.directory, oid, email: row.email };
        const { data, createdAt } = archivedVersion(owner, hash);
        const original = view(data, hash, createdAt);
        try {
            if (
                row.email === PILOT_EMAIL &&
                (data.newMessage !== 'OM' || data.replyAndForward !== 'OM')
            )
                return {
                    original,
                    planned: null,
                    reason: 'Pro převod musí obě volby používat původní OM.',
                };
            const plan = groupPlan(data, row.variant);
            const job = readControl(settings).jobs.find(
                (j) => j.oid === oid && j.email === row.email && j.baseline === hash,
            );
            const prepared = job && readReceipt(settings, job).prepared;
            if (prepared) {
                const copies = archivedVersion(owner, prepared);
                // Review exactly what Outlook returned, even if it reformatted the markup.
                return {
                    original,
                    planned: view(
                        { ...plan, signatures: copies.data.signatures },
                        hash,
                        copies.createdAt,
                    ),
                };
            }
            return { original, planned: view(plan, hash, original.createdAt) };
        } catch (error) {
            return { original, planned: null, reason: reason(error) };
        }
    }

    function command(body: unknown) {
        if (!valid(body)) throw new Problem(400, 'Neplatný požadavek na správu PF.');
        const { operation, targets } = body;
        const control = readControl(settings);
        const changed = new Problem(409, 'Stav se změnil. Obnovte seznam a ověřte náhledy.');
        if (body.revision !== control.revision) throw changed;
        const members = memberMap(settings);
        const stopping = ['stop', 'stop-group', 'disconnect'].includes(operation);
        if (!stopping && (!members || !ongoing(settings, control))) throw changed;
        if (operation === 'start-group') control.enabled = true;
        if (operation === 'stop-group') {
            control.stopped = true;
            control.enabled = false;
        }
        const statuses = reader.list();
        // Validate the entire selection before publishing one atomic revision.
        for (const { email, digest } of targets) {
            let job = control.jobs.find((j) => j.email === email);
            if (stopping) {
                if (!job) throw changed;
                if (job.intent !== 'disconnect')
                    job.intent = operation === 'disconnect' ? 'disconnect' : 'stop';
                continue;
            }
            const member = members?.get(email);
            if (
                !member ||
                !digest ||
                !permitted(settings, { email, oid: member.oid }) ||
                (job && job.oid !== member.oid) ||
                (email === PILOT_EMAIL && targets.length !== 1)
            )
                throw changed;
            const receipt = job && readReceipt(settings, job);
            if (
                receipt?.departed ||
                job?.intent === 'disconnect' ||
                receipt?.state === 'disconnected'
            )
                throw changed;
            const latest = statuses.get(email);
            if (
                receipt?.prepared
                    ? job?.baseline !== digest
                    : latest?.state !== 'ok' || latest.detailDigest !== digest
            )
                throw changed;
            if (!job) {
                job = {
                    email,
                    oid: member.oid,
                    name: member.name,
                    id: randomUUID(),
                    baseline: digest,
                    variant: variant(email),
                    intent: 'none',
                    approved: false,
                    verified: false,
                };
                control.jobs.push(job);
            }
            if (operation === 'approve') {
                if (job.approved) throw changed;
                if (job.baseline !== digest) {
                    job.baseline = digest;
                    job.verified = false;
                }
                job.approved = true;
            } else if (operation === 'verify') {
                if (receipt?.logo && !receipt.logo.installed) throw changed;
                if (receipt?.pending || receipt?.prepared || receipt?.state === 'preparing')
                    throw changed;
                const proposal = campaignPreview(digest);
                if (!proposal?.planned)
                    throw new Problem(422, proposal?.reason ?? 'Chybí náhled podpisu.');
                job.baseline = digest;
                job.verified = true;
            } else {
                if (
                    !job.approved ||
                    !job.verified ||
                    job.baseline !== digest ||
                    job.intent === 'stop' ||
                    receipt?.pending
                )
                    throw changed;
                if (operation === 'start' && email === PILOT_EMAIL && receipt?.state !== 'prepared')
                    throw new Problem(
                        409,
                        'Před převodem OM nejprve samostatně připravte a zkontrolujte kopii.',
                    );
                if (operation === 'start') job.intent = 'start';
                else if (job.intent === 'none') job.intent = 'prepare';
            }
        }
        saveControl(settings, control);
    }
    function preview(hash: string): GroupPfPreview | undefined {
        const result = campaignPreview(hash);
        if (!result) return;
        const draft = logoDraft(settings.roster, result.original);
        return draft ? { ...result, logoDraft: draft } : result;
    }
    return { dashboard, preview, command };
}
