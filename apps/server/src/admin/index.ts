import { resolve } from 'node:path';

import { FORMS_EMAIL, PILOT_EMAIL } from '@outlook-signature-manager/shared';
import { getBooleanEnv, getRequiredEnv } from '../config/env.js';
import { MailboxDirectory, groupId } from '../signatures/directory.js';
import { databasePath, SignatureStore } from '../signatures/store.js';
import { createAdminApp } from './app.js';
import { readFormsActivation } from './activation.js';
import { archiveName, readBackups } from './backups.js';
import { adminIdentity } from './entra.js';
import { startDirectorySync } from './sync.js';
import { groupReader, lucieTrial, readArchive, trialStatus } from '../roaming/archive.js';
import { pfCampaign } from '../roaming/pfCampaign.js';
import { pfTrial } from '../roaming/pfTrial.js';
import { groupSettings } from '../roaming/groupJobs.js';
import { groupPfAdmin } from '../roaming/groupPf.js';

const identity = adminIdentity();
const forms = getBooleanEnv('ADMIN_FORMS_PILOT');
const formsCleared = getBooleanEnv('PF_FORMS_EXCHANGE_CLEARED');
if (formsCleared && !forms) throw new Error('Missing forms pilot approval');
const file = databasePath('pilot', true);
// Fail closed on a missing database, a failed integrity check or the wrong pilot scope.
const existing = new SignatureStore('pilot', file, false, undefined, true);
try {
    const { accounts } = existing.dashboard();
    if (
        accounts[0]?.email !== PILOT_EMAIL ||
        (accounts.length !== 1 &&
            !(forms && accounts.length === 2 && accounts[1].email === FORMS_EMAIL))
    )
        throw new Error('Unexpected account in pilot database');
} finally {
    existing.close();
}

const store = new SignatureStore(
    'pilot',
    file,
    getBooleanEnv('PF_EXCHANGE_CLEARED'),
    undefined,
    false,
    formsCleared,
);
if (forms) store.registerEmptyForms();
const folder = process.env.SIGNATURE_DIRECTORY;
const directory =
    folder && forms
        ? new MailboxDirectory(folder, 'reader', Date.now, readBackups(resolve(archiveName)))
        : undefined;
const stopSync =
    folder && directory && getBooleanEnv('ADMIN_DIRECTORY_SYNC')
        ? startDirectorySync(
              folder,
              groupId,
              getRequiredEnv('ADDIN_PILOT_OID'),
              getRequiredEnv('ADDIN_PROBE_OID'),
          )
        : undefined;
// The deployment bundle runs from service/apps/server/dist/admin.mjs.
const roaming = process.env.ROAMING_DIRECTORY
    ? ({
          directory: process.env.ROAMING_DIRECTORY,
          oid: getRequiredEnv('ADDIN_PILOT_OID'),
          email: PILOT_EMAIL,
      } as const)
    : undefined;
const trial = roaming && lucieTrial(roaming.directory);
const group =
    roaming && folder && getBooleanEnv('ROAMING_GROUP_ENABLED')
        ? groupReader(roaming.directory, folder)
        : undefined;
if (group && roaming && folder) {
    const settings = groupSettings(
        roaming.directory,
        folder,
        () => store.dashboard().campaign.active,
    );
    if (settings) group.groupPf = groupPfAdmin(settings);
    const campaign = pfCampaign(roaming.directory, folder, () => store.dashboard().campaign.active);
    if (campaign) group.campaign = campaign;
    else {
        const test = pfTrial(roaming.directory, folder);
        if (test) group.trial = test;
    }
}
const app = createAdminApp(
    store,
    identity,
    resolve(import.meta.dirname, '../../client/dist'),
    Date.now,
    forms ? readFormsActivation : undefined,
    directory,
    !roaming
        ? undefined
        : getBooleanEnv('ROAMING_GROUP_ENABLED')
          ? group
          : (email) =>
                email === PILOT_EMAIL ? readArchive(roaming) : trialStatus(trial, Date.now()),
);
const server = app.listen(0, '127.0.0.1', () => {
    const address = server.address();
    if (!address || typeof address === 'string') throw new Error('Missing loopback port');
    process.stdout.write(String(address.port) + '\n');
    process.stdin.once('end', stop);
    process.stdin.resume();
});

function stop(): void {
    stopSync?.();
    directory?.close();
    if (server.listening) server.close(() => store.close());
}
process.once('SIGINT', stop);
process.once('SIGTERM', stop);
