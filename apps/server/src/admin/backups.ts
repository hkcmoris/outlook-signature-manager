import { DatabaseSync } from 'node:sqlite';
import type { SignatureVersion } from '@outlook-signature-manager/shared';
import { currentMember, type ReadBackups } from '../signatures/directory.js';
import { digest, inputFrom, original, type Original } from '../signatures/html.js';

// Separate from the two live pilot accounts. Only the offline import tool writes here.
export const archiveName = 'signature-backups.sqlite';

function checked(email: string, oid: string, row: Record<string, unknown>): Original {
    const version = JSON.parse(String(row.original)) as Original;
    if (row.id !== version.id || version.digest !== digest(oid + ':' + email, version))
        throw new Error('Signature backup integrity check failed');
    return version;
}

export function readBackups(file: string): ReadBackups {
    return (members) => {
        const db = new DatabaseSync(file, { readOnly: true, timeout: 500 });
        try {
            const histories = new Map<string, SignatureVersion[]>();
            const query = db.prepare(
                'SELECT id,original FROM backups WHERE oid=? AND email=? ORDER BY rowid',
            );
            for (const [email, { oid }] of members) {
                const versions = query.all(oid, email).map((row) => ({
                    ...checked(email, oid, row),
                    verifiedAt: null,
                }));
                if (versions.length) histories.set(email, versions);
            }
            return histories;
        } finally {
            db.close();
        }
    };
}

export function importBackup(
    file: string,
    folder: string,
    body: Record<string, unknown>,
    now = Date.now(),
): string {
    const { email, oid } = body;
    if (
        typeof email !== 'string' ||
        typeof oid !== 'string' ||
        !currentMember(folder, now, email, oid)
    )
        throw new Error('A matching current directory entry is required');
    const input = inputFrom(body);
    if (input.source === 'edit') throw new Error('Expected an original signature');
    const version = original(oid + ':' + email, input, new Date(now).toISOString());
    const db = new DatabaseSync(file, { timeout: 1000 });
    try {
        db.exec(`
            BEGIN IMMEDIATE;
            CREATE TABLE IF NOT EXISTS backups (
                id TEXT PRIMARY KEY, oid TEXT NOT NULL, email TEXT NOT NULL, original TEXT NOT NULL
            ) STRICT;
            CREATE INDEX IF NOT EXISTS by_owner ON backups(oid,email);
            CREATE TRIGGER IF NOT EXISTS no_update BEFORE UPDATE ON backups
                BEGIN SELECT RAISE(ABORT,'Immutable backup'); END;
            CREATE TRIGGER IF NOT EXISTS no_delete BEFORE DELETE ON backups
                BEGIN SELECT RAISE(ABORT,'Immutable backup'); END;
        `);
        const last = db
            .prepare(
                'SELECT id,original FROM backups WHERE oid=? AND email=? ORDER BY rowid DESC LIMIT 1',
            )
            .get(oid, email);
        if (last) {
            const previous = checked(email, oid, last);
            if (
                previous.name === input.name &&
                previous.source === input.source &&
                previous.newHtml === input.newHtml &&
                previous.replyHtml === input.replyHtml
            ) {
                db.exec('COMMIT');
                return previous.id;
            }
        }
        db.prepare('INSERT INTO backups VALUES (?,?,?,?)').run(
            version.id,
            oid,
            email,
            JSON.stringify(version),
        );
        db.exec('COMMIT');
        return version.id;
    } finally {
        db.close();
    }
}
