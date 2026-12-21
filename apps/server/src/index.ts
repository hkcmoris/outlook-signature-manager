import type { Server } from 'node:http';
import { PILOT_EMAIL } from '@outlook-signature-manager/shared';
import { lucieTrial } from './roaming/archive.js';

import { createApp } from './app.js';
import { getBooleanEnv, getOptionalEnv, getRequiredEnv } from './config/env.js';
import { campaignServices, groupSync, monitorCampaign, roamingSync } from './roaming/sync.js';
import { groupSettings, ownsPilot } from './roaming/groupJobs.js';
import { groupExchange } from './roaming/groupExchange.js';
import { groupWorker, monitorGroup } from './roaming/groupWorker.js';
import { pfCampaign } from './roaming/pfCampaign.js';
import { logger } from './logger.js';
import { databasePath, SignatureStore } from './signatures/store.js';
import { pilotAuthenticator } from './signatures/identity.js';
import { MailboxDirectory } from './signatures/directory.js';

const port = Number(getOptionalEnv('PORT', '3000'));
const mode = getOptionalEnv('SIGNATURE_MODE', 'demo');
if (mode !== 'pilot' && mode !== 'demo') throw new Error('Invalid SIGNATURE_MODE');
const addinOnly = getBooleanEnv('ADDIN_ONLY');
if (addinOnly && mode !== 'pilot') throw new Error('ADDIN_ONLY requires SIGNATURE_MODE=pilot.');
const authenticate = mode === 'pilot' ? pilotAuthenticator() : undefined;
const cleared = getBooleanEnv('PF_EXCHANGE_CLEARED') && mode === 'pilot';
const formsCleared = addinOnly && getBooleanEnv('PF_FORMS_EXCHANGE_CLEARED');
if (formsCleared && !process.env.ADDIN_PROBE_OID) throw new Error('Missing forms mailbox identity');
if ((addinOnly || cleared) && !authenticate) {
    throw new Error('Pilot add-in requires ADDIN_TENANT_ID, ADDIN_CLIENT_ID and ADDIN_PILOT_OID.');
}
const store = new SignatureStore(
    mode,
    databasePath(mode, addinOnly),
    cleared,
    undefined,
    addinOnly,
    formsCleared,
);
const directory =
    addinOnly && process.env.SIGNATURE_DIRECTORY
        ? new MailboxDirectory(process.env.SIGNATURE_DIRECTORY, 'writer')
        : undefined;
const folder = addinOnly && authenticate && process.env.ROAMING_DIRECTORY;
const trial = folder && lucieTrial(folder);
const campaignActive = () => store.dashboard().campaign.active;
const campaign =
    folder && getBooleanEnv('ROAMING_GROUP_ENABLED')
        ? pfCampaign(folder, getRequiredEnv('SIGNATURE_DIRECTORY'), campaignActive)
        : undefined;
const stopMonitor = campaign && monitorCampaign(campaign);
const settings =
    folder && getBooleanEnv('ROAMING_GROUP_ENABLED')
        ? groupSettings(folder, getRequiredEnv('SIGNATURE_DIRECTORY'), campaignActive)
        : undefined;
const worker =
    settings &&
    groupWorker(settings, {
        ...campaignServices(),
        exception: groupExchange(getRequiredEnv('ROAMING_GROUP_EXCHANGE_DIRECTORY')),
    });
const stopGroup = worker && monitorGroup(worker);
const imports = !folder
    ? undefined
    : getBooleanEnv('ROAMING_GROUP_ENABLED')
      ? {
            ownsPilot: settings && (() => ownsPilot(settings)),
            group: groupSync(
                folder,
                getRequiredEnv('SIGNATURE_DIRECTORY'),
                undefined,
                undefined,
                Date.now,
                campaignActive,
                campaign,
                worker,
            ),
        }
      : {
            pilot: roamingSync({
                directory: folder,
                oid: getRequiredEnv('ADDIN_PILOT_OID'),
                email: PILOT_EMAIL,
            }),
            trial: trial ? roamingSync(trial) : undefined,
        };
const app = createApp(store, authenticate, undefined, directory, imports);

const server = app.listen(port, '127.0.0.1', () => {
    // The Windows service publishes TLS with HTTP.sys and keeps the private key
    // in the machine store. Tell the parent which loopback port we acquired.
    if (addinOnly && port === 0) {
        const address = server.address();
        if (!address || typeof address === 'string') throw new Error('Missing loopback port');
        process.stdout.write(String(address.port) + '\n');
        process.stdin.on('end', () => void shutdown('parent disconnected', server));
        process.stdin.resume();
    }
    logger.info({ port, mode, addinOnly }, 'Server listening');
});

let isShuttingDown = false;

async function shutdown(reason: string, server: Server): Promise<void> {
    if (isShuttingDown) {
        return;
    }

    isShuttingDown = true;
    stopMonitor?.();
    stopGroup?.();

    logger.info({ reason }, 'Server shutting down');

    await new Promise<void>((resolve, reject) => {
        server.close((error) => {
            if (error) {
                reject(error);
                return;
            }

            resolve();
        });
    });

    directory?.close();
    store.close();
    logger.info('Server stopped');
}

process.on('SIGINT', () => {
    void shutdown('SIGINT', server).then(() => {
        process.exit(0);
    });
});

process.on('SIGTERM', () => {
    void shutdown('SIGTERM', server).then(() => {
        process.exit(0);
    });
});

process.on('unhandledRejection', (reason) => {
    logger.error({ reason }, 'Unhandled rejection');
    process.exitCode = 1;
});

process.on('uncaughtException', (error) => {
    logger.fatal({ error }, 'Uncaught exception');
    process.exit(1);
});
