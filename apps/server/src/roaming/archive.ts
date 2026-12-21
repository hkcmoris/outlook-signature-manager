import { createHash } from 'node:crypto';
import { existsSync, realpathSync } from 'node:fs';
import { isAbsolute, join, relative, sep } from 'node:path';
import { fileURLToPath } from 'node:url';
import { DatabaseSync } from 'node:sqlite';
import {
    LUCIE_EMAIL,
    PILOT_EMAIL,
    type RoamingStatus,
    type RoamingSnapshot,
} from '@outlook-signature-manager/shared';
import { currentMember, groupMembers } from '../signatures/directory.js';
import { roamingPreview } from '../signatures/html.js';
import type { RoamingData } from './ows.js';
import type { GroupPfAdmin } from './groupPf.js';

export interface MailboxArchive {
    directory: string;
    oid: string;
    email: string;
}

export type Archive = MailboxArchive &
    ({ email: typeof PILOT_EMAIL } | { email: typeof LUCIE_EMAIL; roster: string; until: number });

export function lucieTrial(
    directory: string,
    env: NodeJS.ProcessEnv = process.env,
): Archive | undefined {
    const { SIGNATURE_DIRECTORY: roster, ROAMING_LUCIE_OID: oid, ROAMING_LUCIE_UNTIL: end } = env;
    if (
        !roster ||
        !oid ||
        oid === env.ADDIN_PILOT_OID ||
        oid === env.ADDIN_PROBE_OID ||
        !end ||
        !end.endsWith('Z') ||
        !Number.isFinite(Date.parse(end))
    )
        return;
    return { directory, oid, email: LUCIE_EMAIL, roster, until: Date.parse(end) };
}

function archiveFile(directory: string): string {
    const root = fileURLToPath(new URL('../../../../', import.meta.url));
    const folder = realpathSync(directory);
    const path = relative(realpathSync(root), folder);
    if (!isAbsolute(directory) || (!isAbsolute(path) && !path.startsWith('..' + sep)))
        throw new Error('Roaming archive must be outside the repository');
    return join(folder, 'roaming.sqlite');
}

type Result = { state: 'ok'; data: RoamingData } | { state: 'error' | 'consent'; reason: string };

export function digest(oid: string, email: string, original: string): string {
    return createHash('sha256')
        .update(JSON.stringify([oid, email, original]))
        .digest('hex');
}

function write<T>(directory: string, operation: (db: DatabaseSync) => T): T {
    const db = new DatabaseSync(archiveFile(directory), { timeout: 100 });
    try {
        db.exec(`
            BEGIN IMMEDIATE;
            CREATE TABLE IF NOT EXISTS snapshots (
                oid TEXT NOT NULL, email TEXT NOT NULL, created TEXT NOT NULL,
                digest TEXT NOT NULL, original TEXT NOT NULL
            ) STRICT;
            CREATE INDEX IF NOT EXISTS snapshots_mailbox ON snapshots (oid, email);
            CREATE INDEX IF NOT EXISTS snapshots_digest ON snapshots (digest);
            CREATE TRIGGER IF NOT EXISTS no_update BEFORE UPDATE ON snapshots
                BEGIN SELECT RAISE(ABORT,'Immutable snapshot'); END;
            CREATE TRIGGER IF NOT EXISTS no_delete BEFORE DELETE ON snapshots
                BEGIN SELECT RAISE(ABORT,'Immutable snapshot'); END;
            CREATE TABLE IF NOT EXISTS status (
                oid TEXT NOT NULL, email TEXT NOT NULL, attempted TEXT NOT NULL,
                synced TEXT, state TEXT NOT NULL, reason TEXT, PRIMARY KEY (oid,email)
            ) STRICT;
        `);
        const result = operation(db);
        db.exec('COMMIT');
        return result;
    } finally {
        db.close();
    }
}

// Claim before exchanging credentials, even across a restart. No retry on denial.
export function claimTrial(archive: Archive, now: number): boolean {
    if (
        archive.email !== LUCIE_EMAIL ||
        now >= archive.until ||
        !currentMember(archive.roster, now, archive.email, archive.oid)
    )
        return false;
    return write(
        archive.directory,
        (db) =>
            db
                .prepare(
                    "INSERT INTO status VALUES (?,?,?,NULL,'waiting',NULL) ON CONFLICT(oid,email) DO NOTHING",
                )
                .run(archive.oid, archive.email, new Date(now).toISOString()).changes === 1,
    );
}

// Never write to the live signature store. Commit both defaults and all formats together.
export function recordAttempt(
    { directory, oid, email }: MailboxArchive,
    attemptedAt: string,
    completedAt: string,
    result: Result,
): void {
    write(directory, (db) => {
        if (result.state === 'ok') {
            const original = JSON.stringify(result.data);
            const hash = digest(oid, email, original);
            const last = db
                .prepare(
                    'SELECT digest,original FROM snapshots WHERE oid=? AND email=? ORDER BY rowid DESC LIMIT 1',
                )
                .get(oid, email);
            if (last?.digest !== hash || last.original !== original) {
                db.prepare('INSERT INTO snapshots VALUES (?,?,?,?,?)').run(
                    oid,
                    email,
                    completedAt,
                    hash,
                    original,
                );
            }
        }
        db.prepare(
            `INSERT INTO status VALUES (?,?,?,?,?,?)
            ON CONFLICT(oid,email) DO UPDATE SET attempted=excluded.attempted,
                synced=coalesce(excluded.synced,status.synced), state=excluded.state, reason=excluded.reason`,
        ).run(
            oid,
            email,
            attemptedAt,
            result.state === 'ok' ? completedAt : null,
            result.state,
            result.state === 'ok' ? null : result.reason,
        );
    });
}

export function hasOriginal({ directory, oid, email }: MailboxArchive, data: RoamingData): boolean {
    const original = JSON.stringify(data);
    const db = new DatabaseSync(archiveFile(directory), { readOnly: true, timeout: 100 });
    try {
        return !!db
            .prepare(
                'SELECT 1 FROM snapshots WHERE oid=? AND email=? AND digest=? AND original=? LIMIT 1',
            )
            .get(oid, email, digest(oid, email, original), original);
    } finally {
        db.close();
    }
}

// Workers reconcile against the approved snapshot even after Outlook starts returning
// the campaign defaults. The archive never accepts a digest without its bound identity.
export function originalByDigest(owner: MailboxArchive, hash: string): RoamingData {
    return archivedVersion(owner, hash).data;
}

export function archivedVersion({ directory, oid, email }: MailboxArchive, hash: string) {
    const db = new DatabaseSync(archiveFile(directory), { readOnly: true, timeout: 100 });
    try {
        const row = db
            .prepare(
                'SELECT original,created FROM snapshots WHERE oid=? AND email=? AND digest=? ORDER BY rowid DESC LIMIT 1',
            )
            .get(oid, email, hash);
        const value = row?.original;
        if (typeof value !== 'string' || digest(oid, email, value) !== hash)
            throw new Error('Invalid original');
        return { data: JSON.parse(value) as RoamingData, createdAt: String(row?.created) };
    } finally {
        db.close();
    }
}

export function readArchive({ directory, oid, email }: MailboxArchive): RoamingStatus {
    const file = archiveFile(directory);
    const empty = { attemptedAt: null, syncedAt: null, snapshot: null };
    if (!existsSync(file)) return { ...empty, state: 'waiting' };
    const db = new DatabaseSync(file, { readOnly: true, timeout: 100 });
    try {
        const row = db
            .prepare(
                `SELECT state,attempted,synced,created,digest,original FROM status
            LEFT JOIN snapshots USING (oid,email) WHERE oid=? AND email=?
            ORDER BY snapshots.rowid DESC LIMIT 1`,
            )
            .get(oid, email);
        if (!row) return { ...empty, state: 'waiting' };
        const { state, attempted, synced, created, digest: hash, original } = row;
        if (state === 'waiting') {
            const attemptedAt = String(attempted);
            return {
                ...empty,
                attemptedAt,
                state: Date.now() - Date.parse(attemptedAt) < 60_000 ? 'waiting' : 'error',
            };
        }
        if (state !== 'ok' && state !== 'error' && state !== 'consent')
            throw new Error('Invalid status');
        const status = {
            state,
            attemptedAt: String(attempted),
            syncedAt: synced ? String(synced) : null,
        } as const;
        if (!synced && state !== 'ok' && !original) return { ...status, snapshot: null };
        if (
            typeof original !== 'string' ||
            typeof hash !== 'string' ||
            digest(oid, email, original) !== hash
        )
            throw new Error('Invalid roaming snapshot');
        const data = JSON.parse(original) as RoamingData;
        return {
            ...status,
            snapshot: {
                digest: hash,
                createdAt: String(created),
                newMessage: data.newMessage,
                replyAndForward: data.replyAndForward,
                signatures: data.signatures.map(({ name, html, text, rtf }) => ({
                    name,
                    preview: roamingPreview(html),
                    text,
                    formats: rtf ? ['htm', 'txt', 'rtf'] : ['htm', 'txt'],
                })),
            },
        };
    } finally {
        db.close();
    }
}

export function trialStatus(archive: Archive | undefined, now: number): RoamingStatus | undefined {
    if (
        archive?.email !== LUCIE_EMAIL ||
        !currentMember(archive.roster, now, archive.email, archive.oid)
    )
        return;
    const result = readArchive(archive);
    if (!result.attemptedAt && now >= archive.until) return;
    return { ...result, automatic: false };
}

// Keep large images and personal text out of the periodically refreshed dashboard.
// The digest identifies a single snapshot, never a permission to fetch it.
export interface GroupReader {
    groupPf?: GroupPfAdmin;
    list(): Map<string, RoamingStatus>;
    detail(hash: string): RoamingSnapshot | undefined;
    campaign?: {
        status(): RoamingStatus['pfCampaign'];
        start(digest: string): void;
        restore(digest: string): void;
    };
    trial?: {
        status(): RoamingStatus['pfTrial'];
        queue(hash: string): void;
    };
}

export function groupReader(directory: string, roster: string, clock = Date.now): GroupReader {
    return {
        list() {
            const result = new Map<string, RoamingStatus>();
            const members = groupMembers(roster, clock());
            if (!members?.size) return result;
            const empty = { automatic: true, attemptedAt: null, syncedAt: null, snapshot: null };
            let db: DatabaseSync | undefined;
            try {
                const file = archiveFile(directory);
                if (existsSync(file)) db = new DatabaseSync(file, { readOnly: true, timeout: 100 });
                const query = db?.prepare(`
                    SELECT state, attempted, synced,
                        (SELECT digest FROM snapshots WHERE oid=s.oid AND email=s.email
                         ORDER BY rowid DESC LIMIT 1) AS digest
                    FROM status s WHERE oid=? AND email=?
                `);
                for (const [email, { oid }] of members) {
                    const row = query?.get(oid, email);
                    if (!row) {
                        result.set(email, { ...empty, state: 'waiting' });
                        continue;
                    }
                    const { state, attempted, synced, digest } = row;
                    result.set(email, {
                        ...empty,
                        state: state === 'ok' || state === 'consent' ? state : 'error',
                        attemptedAt: String(attempted),
                        syncedAt: synced ? String(synced) : null,
                        ...(typeof digest === 'string' && { detailDigest: digest }),
                    });
                }
            } catch {
                for (const email of members.keys()) result.set(email, { ...empty, state: 'error' });
            } finally {
                db?.close();
            }
            return result;
        },
        detail(hash) {
            if (!/^[a-f0-9]{64}$/.test(hash)) return;
            const members = groupMembers(roster, clock());
            if (!members?.size) return;
            const file = archiveFile(directory);
            if (!existsSync(file)) return;
            const db = new DatabaseSync(file, { readOnly: true, timeout: 100 });
            let row;
            try {
                row = db
                    .prepare('SELECT email, oid FROM snapshots WHERE digest=? LIMIT 1')
                    .get(hash);
            } finally {
                db.close();
            }
            if (
                !row ||
                typeof row.oid !== 'string' ||
                typeof row.email !== 'string' ||
                members.get(row.email)?.oid !== row.oid
            )
                return;
            const { snapshot } = readArchive({ directory, email: row.email, oid: row.oid });
            return snapshot?.digest === hash ? snapshot : undefined;
        },
    };
}
