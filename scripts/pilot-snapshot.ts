import { backup, DatabaseSync } from 'node:sqlite';
import { join, dirname } from 'node:path';
import { randomUUID } from 'node:crypto';
import { PILOT_EMAIL, PF_HTML } from '@outlook-signature-manager/shared';
import { SignatureStore, databasePath } from '../apps/server/src/signatures/store.js';

const action = process.argv[2];
if (action !== 'base' && action !== 'campaign' && action !== 'check') {
    throw new Error('Expected base, campaign or check');
}
const campaign = action === 'campaign';
const source = databasePath('pilot', true);

function inspect(file: string): number {
    const store = new SignatureStore('pilot', file, campaign, undefined, true);
    try {
        const state = store.dashboard();
        const [account] = state.accounts;
        if (
            state.accounts.length !== 1 ||
            account.email !== PILOT_EMAIL ||
            !account.verifiedId ||
            account.status !== 'verified' ||
            account.conflict ||
            account.verifiedId !== account.versions.at(-1)?.id
        ) {
            throw new Error('Verify the pilot signature and resolve conflicts first.');
        }
        if (campaign && (!state.campaign.active || account.baselineId !== account.verifiedId)) {
            throw new Error('Expected a current campaign assignment with a verified baseline.');
        }
        for (const mode of ['new', 'reply'] as const) {
            const html = store.signature(PILOT_EMAIL, mode);
            if (!html || html.includes(PF_HTML) !== campaign) {
                throw new Error('Unexpected signature content.');
            }
        }
        return state.revision;
    } finally {
        store.close();
    }
}

const revision = inspect(source);
if (action === 'check') {
    console.log('Verified pilot, revision', revision);
} else {
    const path = join(dirname(source), 'pilot-backend-' + randomUUID() + '.sqlite');
    const db = new DatabaseSync(source, { readOnly: true });
    try {
        if (db.prepare('SELECT id FROM versions WHERE email <> ?').get(PILOT_EMAIL)) {
            throw new Error('The pilot contains unrelated signatures.');
        }
        await backup(db, path);
    } finally {
        db.close();
    }
    if (inspect(path) !== revision || inspect(source) !== revision) {
        throw new Error('Concurrent modification. Verify and try again.');
    }
    console.log(path);
}
