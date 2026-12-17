import type { Server } from 'node:http';

import { createApp } from './app.js';
import { getBooleanEnv, getOptionalEnv } from './config/env.js';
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
const app = createApp(store, authenticate, undefined, directory);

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
