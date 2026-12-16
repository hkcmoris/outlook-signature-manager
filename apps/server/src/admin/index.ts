import { resolve } from 'node:path';

import { PILOT_EMAIL } from '@outlook-signature-manager/shared';
import { getBooleanEnv } from '../config/env.js';
import { databasePath, SignatureStore } from '../signatures/store.js';
import { createAdminApp } from './app.js';
import { adminIdentity } from './entra.js';

const identity = adminIdentity();
const file = databasePath('pilot', true);
// Fail closed on a missing database, a failed integrity check or the wrong pilot scope.
const existing = new SignatureStore('pilot', file, false, undefined, true);
try {
    const { accounts } = existing.dashboard();
    if (accounts.length !== 1 || accounts[0].email !== PILOT_EMAIL)
        throw new Error('Expected only the configured pilot account');
} finally {
    existing.close();
}

const store = new SignatureStore('pilot', file, getBooleanEnv('PF_EXCHANGE_CLEARED'));
// The deployment bundle runs from service/apps/server/dist/admin.mjs.
const app = createAdminApp(store, identity, resolve(import.meta.dirname, '../../client/dist'));
const server = app.listen(0, '127.0.0.1', () => {
    const address = server.address();
    if (!address || typeof address === 'string') throw new Error('Missing loopback port');
    process.stdout.write(String(address.port) + '\n');
    process.stdin.once('end', stop);
    process.stdin.resume();
});

function stop(): void {
    if (server.listening) server.close(() => store.close());
}
process.once('SIGINT', stop);
process.once('SIGTERM', stop);
