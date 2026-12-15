import type { Server } from 'node:http';

import { createApp } from './app.js';
import { getOptionalEnv } from './config/env.js';
import { logger } from './logger.js';
import { databasePath, SignatureStore } from './signatures/store.js';
import { pilotAuthenticator } from './signatures/identity.js';

const port = Number(getOptionalEnv('PORT', '3000'));
const mode = getOptionalEnv('SIGNATURE_MODE', 'demo');
if (mode !== 'pilot' && mode !== 'demo') throw new Error('Invalid SIGNATURE_MODE');
const authenticate = mode === 'pilot' ? pilotAuthenticator() : undefined;
const cleared = mode === 'pilot' && process.env.PF_EXCHANGE_CLEARED === 'true';
if (cleared && !authenticate) {
    throw new Error('Pilot PF requires ADDIN_TENANT_ID, ADDIN_CLIENT_ID and ADDIN_PILOT_OID.');
}
const store = new SignatureStore(mode, databasePath(mode), cleared);
const app = createApp(store, authenticate);

const server = app.listen(port, '127.0.0.1', () => {
    logger.info({ port, mode }, 'Server listening');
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
