import { lstatSync } from 'node:fs';
import { join } from 'node:path';
import { DatabaseSync } from 'node:sqlite';

// Standalone Node 24 tool, deployed without the application or its dependencies.
export function rearm(directory, email, oid, attempted) {
    const file = join(directory, 'roaming.sqlite');
    if (
        email !== 'lucie.kobakova@hagemann.cz' ||
        !/^[\da-f]{8}-(?:[\da-f]{4}-){3}[\da-f]{12}$/.test(oid) ||
        !Number.isFinite(Date.parse(attempted)) ||
        new Date(attempted).toISOString() !== attempted ||
        !lstatSync(file).isFile()
    ) {
        throw new Error('Invalid trial or archive');
    }

    const db = new DatabaseSync(file, { timeout: 1000 });
    try {
        // Deliberately fail if the one-time history table already exists, even after another denial.
        db.exec(`
            BEGIN IMMEDIATE;
            CREATE TABLE lucie_trial_history (
                oid TEXT NOT NULL, email TEXT PRIMARY KEY, attempted TEXT NOT NULL,
                synced TEXT, state TEXT NOT NULL, reason TEXT NOT NULL, rearmed TEXT NOT NULL
            ) STRICT;
            CREATE TRIGGER trial_no_update BEFORE UPDATE ON lucie_trial_history
                BEGIN SELECT RAISE(ABORT,'Immutable trial history'); END;
            CREATE TRIGGER trial_no_delete BEFORE DELETE ON lucie_trial_history
                BEGIN SELECT RAISE(ABORT,'Immutable trial history'); END;
        `);
        const archived = db
            .prepare(
                `
            INSERT INTO lucie_trial_history (oid,email,attempted,synced,state,reason,rearmed)
            SELECT oid,email,attempted,synced,state,reason,? FROM status
            WHERE email=? AND oid=? AND attempted=?
              AND state='consent' AND reason='AADSTS65001' AND synced IS NULL
              AND (SELECT count(*) FROM status WHERE email=? OR oid=?)=1
              AND NOT EXISTS (SELECT 1 FROM snapshots WHERE email=? OR oid=?)
        `,
            )
            .run(new Date().toISOString(), email, oid, attempted, email, oid, email, oid);
        if (archived.changes !== 1) throw new Error('Previous consent failure not confirmed');
        const removed = db
            .prepare(
                `
            DELETE FROM status WHERE email=? AND oid=? AND attempted=?
              AND state='consent' AND reason='AADSTS65001' AND synced IS NULL
        `,
            )
            .run(email, oid, attempted);
        if (removed.changes !== 1) throw new Error('Previous trial changed');
        db.exec('COMMIT');
    } finally {
        // Closing SQLite rolls back any uncommitted transaction, including history creation.
        db.close();
    }
}

// After consent, stop HagemannOutlookPilot and run with email, OID and exact attempted UTC.
// Restart the pilot to clear the in-memory retry block. The original expiry still applies.
if (import.meta.main) {
    try {
        if (
            process.platform !== 'win32' ||
            process.env.COMPUTERNAME !== 'WIN-ABRA' ||
            process.argv.length !== 5
        ) {
            throw new Error('Unexpected host or arguments');
        }
        rearm('C:\\ProgramData\\HagemannOutlookRoaming\\data', ...process.argv.slice(2));
        process.stdout.write('Archived previous denial and enabled one further trial.\n');
    } catch {
        process.stderr.write(
            'Trial unchanged. Check host, archive, identity and previous attempt.\n',
        );
        process.exitCode = 1;
    }
}
