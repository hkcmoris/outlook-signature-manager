import { lstatSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { PILOT_EMAIL } from '@outlook-signature-manager/shared';
import { digest } from './archive.js';
import { type Job, type Settings } from './groupJobs.js';
import { logoCopy } from './logoCopy.js';
import { readLogoDraft } from './logoDraft.js';
import type { RoamingData } from './ows.js';
import { PfWriteError } from './pfWriter.js';

// A draft alone is never permission to write. An operator must separately pin
// the complete target (including defaults) for one mailbox, job and source.
export function logoApproval(settings: Settings, job: Job): string | undefined {
    if (job.email === PILOT_EMAIL || job.intent !== 'none' || !job.approved || job.verified) return;
    const path = join(settings.roster, 'logo-approval-' + job.id + '.json');
    const file = lstatSync(path, { throwIfNoEntry: false });
    if (!file) return;
    if (!file.isFile() || file.size > 2048) throw new PfWriteError('conflict');
    const item = JSON.parse(readFileSync(path, 'utf8')) as Record<string, unknown>;
    if (
        item?.id !== job.id ||
        item.email !== job.email ||
        item.oid !== job.oid ||
        item.baseline !== job.baseline ||
        typeof item.target !== 'string' ||
        !/^[a-f0-9]{64}$/.test(item.target) ||
        typeof item.until !== 'number' ||
        !Number.isSafeInteger(item.until) ||
        item.until <= settings.clock()
    )
        return;
    return item.target;
}

export function logoPlan(settings: Settings, job: Job, original: RoamingData) {
    const draft = readLogoDraft(settings.roster, job.baseline);
    if (!draft || digest(job.oid, job.email, JSON.stringify(original)) !== job.baseline)
        throw new PfWriteError('conflict');
    const plan = logoCopy(
        original,
        draft.sourceSha256,
        Buffer.from(draft.pngBase64, 'base64'),
        draft.sourceType,
    );
    return { plan, target: digest(job.oid, job.email, JSON.stringify(plan)) };
}
