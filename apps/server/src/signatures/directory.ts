import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { DatabaseSync } from 'node:sqlite';
import {
    FORMS_EMAIL,
    PILOT_EMAIL,
    type Account,
    type Dashboard,
    type SignatureVersion,
} from '@outlook-signature-manager/shared';

export const groupId = 'b89379eb-5b3f-48af-8ea9-369be44d83f6';
const staleMs = 90 * 60_000;
const maxAgeMs = 24 * 60 * 60_000;
type Activity = NonNullable<Account['activity']>;
type Members = Map<string, { oid: string; name: string }>;

interface Roster {
    syncedAt: string;
    memberCount: number;
    members: Members;
    direct?: Members;
}

function object(value: unknown): value is Record<string, unknown> {
    return !!value && typeof value === 'object' && !Array.isArray(value);
}

function utc(value: unknown): value is string {
    return (
        typeof value === 'string' &&
        /^\d{4}-\d\d-\d\dT\d\d:\d\d:\d\d(?:\.\d{1,7})?(?:Z|\+00:00)$/.test(value) &&
        Number.isFinite(Date.parse(value)) &&
        new Date(value).toISOString().slice(0, 19) === value.slice(0, 19)
    );
}

// Only the sync job writes the roster. Both services read a complete replacement on each call.
function readRoster(folder: string, now: number): Roster | undefined {
    try {
        const source = readFileSync(join(folder, 'roster.json'), 'utf8').replace(/^\uFEFF/, '');
        return parseRoster(JSON.parse(source), now);
    } catch {
        return;
    }
}

export function validRoster(data: unknown, now: number): boolean {
    return !!parseRoster(data, now);
}

// Never infer membership from a direct assignment, a legacy roster or a cached dashboard.
export function groupMembers(folder: string, now: number): Members | undefined {
    const roster = readRoster(folder, now);
    if (roster && now - Date.parse(roster.syncedAt) < staleMs) return roster.direct;
}

export function currentMember(folder: string, now: number, email: string, oid: string): boolean {
    const roster = readRoster(folder, now);
    return (
        !!roster &&
        !!oid &&
        now - Date.parse(roster.syncedAt) < staleMs &&
        email !== PILOT_EMAIL &&
        email !== FORMS_EMAIL &&
        roster.members.get(email)?.oid === oid
    );
}

export type ReadBackups = (members: Roster['members']) => Map<string, SignatureVersion[]>;

function parseRoster(data: unknown, now: number): Roster | undefined {
    if (!object(data) || data.groupId !== groupId || !Array.isArray(data.members)) return;
    const { syncedAt, memberCount } = data;
    if (
        !utc(syncedAt) ||
        Date.parse(syncedAt) > now + 60_000 ||
        typeof memberCount !== 'number' ||
        !Number.isSafeInteger(memberCount) ||
        memberCount < 0 ||
        // The two direct assignments can overlap the group.
        data.members.length < memberCount ||
        data.members.length > memberCount + 2
    )
        return;

    const members: Members = new Map();
    const direct: Members = new Map();
    let marked = 0;
    const seen = new Set<string>();
    for (const entry of data.members as unknown[]) {
        if (!object(entry)) return;
        const { oid, email, name } = entry;
        if (
            typeof oid !== 'string' ||
            !/^[a-f0-9]{8}(?:-[a-f0-9]{4}){3}-[a-f0-9]{12}$/.test(oid) ||
            oid === '00000000-0000-0000-0000-000000000000' ||
            seen.has(oid) ||
            typeof email !== 'string' ||
            email.length > 254 ||
            !/^[a-z0-9._%+'-]+@[a-z0-9.-]+\.[a-z]{2,}$/.test(email) ||
            members.has(email) ||
            typeof name !== 'string' ||
            !name.trim() ||
            /\p{Cc}/u.test(name) ||
            name.length > 256
        )
            return;
        const member = { oid, name: name.trim() };
        if (Object.hasOwn(entry, 'inGroup')) {
            if (typeof entry.inGroup !== 'boolean') return;
            if (entry.inGroup) direct.set(email, member);
            else if (email !== PILOT_EMAIL && email !== FORMS_EMAIL) return;
            marked++;
        }
        members.set(email, member);
        seen.add(oid);
    }
    if (!members.has(PILOT_EMAIL) || !members.has(FORMS_EMAIL)) return;
    if (!marked) return { syncedAt, memberCount, members };
    if (marked !== members.size || direct.size !== memberCount) return;
    return { syncedAt, memberCount, members, direct };
}

// This is an administrative projection, never a signature source or an authorization decision.
export class MailboxDirectory {
    private db?: DatabaseSync;
    private last?: Roster;

    constructor(
        private readonly folder: string,
        private readonly role: 'reader' | 'writer',
        private readonly clock: () => number = Date.now,
        private readonly readBackups?: ReadBackups,
    ) {
        // The first admin visit should distinguish an empty database from unavailable tracking.
        if (role === 'writer') this.open();
    }

    private open(): DatabaseSync | undefined {
        if (this.db) return this.db;
        try {
            this.db = new DatabaseSync(join(this.folder, 'activity', 'activity.sqlite'), {
                readOnly: this.role === 'reader',
                timeout: 50,
            });
            if (this.role === 'writer') {
                this.db.exec(`CREATE TABLE IF NOT EXISTS activity (
                    oid TEXT NOT NULL, email TEXT NOT NULL,
                    automaticAt TEXT, manualAt TEXT, PRIMARY KEY (oid, email)
                ) STRICT`);
            }
            return this.db;
        } catch {
            this.close();
            return;
        }
    }

    close(): void {
        this.db?.close();
        this.db = undefined;
    }

    record(oid: string, sender: string, launch: 'auto' | 'manual'): void {
        if (this.role !== 'writer' || (launch !== 'auto' && launch !== 'manual')) return;
        const now = this.clock();
        const roster = readRoster(this.folder, now);
        if (
            !roster ||
            now - Date.parse(roster.syncedAt) > maxAgeMs ||
            !oid ||
            roster.members.get(sender)?.oid !== oid
        )
            return;
        const column = launch === 'auto' ? 'automaticAt' : 'manualAt';
        const sql = `
            INSERT INTO activity (oid, email, ${column}) VALUES (?, ?, ?)
            ON CONFLICT(oid, email) DO UPDATE SET ${column}=excluded.${column}
            WHERE ${column} IS NULL OR ${column}<excluded.${column}
        `;
        try {
            this.open()?.prepare(sql).run(oid, sender, new Date(now).toISOString());
        } catch {
            // A lock or an unavailable activity store must never interrupt composing a message.
            this.close();
        }
    }

    private activity(roster: Roster): Map<string, Activity> | undefined {
        const db = this.open();
        if (!db) return;
        const result = new Map<string, Activity>();
        try {
            const rows = db.prepare('SELECT oid, email, automaticAt, manualAt FROM activity').all();
            for (const { oid, email, automaticAt, manualAt } of rows) {
                if (typeof email !== 'string' || roster.members.get(email)?.oid !== oid) continue;
                if (automaticAt !== null && !utc(automaticAt)) return;
                if (manualAt !== null && !utc(manualAt)) return;
                result.set(email, { automaticAt, manualAt });
            }
            return result;
        } catch {
            this.close();
            return;
        }
    }

    present(state: Dashboard): Dashboard {
        if (state.mode !== 'pilot') return state;
        const now = this.clock();
        const current = readRoster(this.folder, now);
        const roster = current ?? this.last;
        this.last = roster;
        const activity = roster && this.activity(roster);
        const stale = !current || now - Date.parse(current.syncedAt) >= staleMs;
        const backups = new Map<string, SignatureVersion[]>();
        let backupsUnavailable = false;
        if (this.role === 'reader' && this.readBackups) {
            if (current && !stale) {
                try {
                    for (const [email, history] of this.readBackups(current.members))
                        backups.set(email, history);
                } catch {
                    backupsUnavailable = true;
                }
            } else backupsUnavailable = true;
        }
        // Keep historical signals, but never imply current coverage after tracking has stopped.
        const waiting =
            current && now - Date.parse(current.syncedAt) <= maxAgeMs
                ? { automaticAt: null, manualAt: null }
                : null;
        const accounts = new Map(
            state.accounts
                .filter((account) => !account.directoryOnly)
                .map((account) => [account.email, account]),
        );
        for (const [email, { name }] of roster?.members ?? []) {
            if (!accounts.has(email)) {
                const versions = backups.get(email) ?? [];
                accounts.set(email, {
                    email,
                    name,
                    directoryOnly: true,
                    ...(backupsUnavailable && { backupUnavailable: true }),
                    group: 'Podpisy HAGEMANN',
                    versions,
                    verifiedId: null,
                    baselineId: null,
                    conflict: false,
                    status: versions.length ? 'pending' : 'missing',
                    eligible: false,
                });
            }
        }
        return {
            ...state,
            directory: {
                syncedAt: roster?.syncedAt ?? null,
                memberCount: roster?.memberCount ?? 0,
                stale,
                ...(backupsUnavailable && { backupsUnavailable: true }),
            },
            accounts: [...accounts.values()].map((account) => ({
                ...account,
                activity:
                    activity && roster?.members.has(account.email)
                        ? (activity.get(account.email) ?? waiting)
                        : null,
            })),
        };
    }
}
