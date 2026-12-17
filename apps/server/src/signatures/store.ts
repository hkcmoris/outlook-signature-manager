import { DatabaseSync } from 'node:sqlite';
import { mkdirSync, realpathSync } from 'node:fs';
import { join, relative, isAbsolute, sep } from 'node:path';
import { homedir } from 'node:os';
import { fileURLToPath } from 'node:url';
import {
    FORMS_EMAIL,
    PF_END,
    PF_HTML,
    PILOT_EMAIL,
    type Dashboard,
    type Account,
    type SignatureInput,
    type Mode,
    type SignatureVersion,
} from '@outlook-signature-manager/shared';
import { digest, original, Problem, type Original } from './html.js';

export function databasePath(mode: Dashboard['mode'], readOnly = false): string {
    const home = process.env.LOCALAPPDATA || join(homedir(), '.local', 'share');
    const folder = join(home, 'Hagemann', 'OutlookSignatureManager');
    if (!readOnly) mkdirSync(folder, { recursive: true, mode: 0o700 });
    const repo = fileURLToPath(new URL('../../../../', import.meta.url));
    const path = relative(realpathSync(repo), realpathSync(folder));
    if (!isAbsolute(path) && !path.startsWith('..' + sep))
        throw new Error('Signature data must be outside the repository');
    return join(folder, mode + '.sqlite');
}

interface Settings {
    mode: Dashboard['mode'];
    revision: number;
    endedAt: string | null;
}

type Row = Pick<Account, 'email' | 'name' | 'group' | 'verifiedId' | 'baselineId'>;
type StoredAccount = Row & Pick<Account, 'versions'>;

const formsName = 'Formuláře HAGEMANN';
const formsGroup = 'Web';
const formsOriginal: SignatureInput = {
    source: 'new-outlook',
    name: 'Bez podpisu',
    newHtml: null,
    replyHtml: null,
};

function verifiedEmptyForms(account: StoredAccount): boolean {
    const [version] = account.versions;
    return (
        account.email === FORMS_EMAIL &&
        account.name === formsName &&
        account.group === formsGroup &&
        account.versions.length === 1 &&
        !!account.verifiedId &&
        version.id === account.verifiedId &&
        (account.baselineId === null || account.baselineId === version.id) &&
        !!version.verifiedAt &&
        version.verifiedAt === version.createdAt &&
        version.name === formsOriginal.name &&
        version.source === formsOriginal.source &&
        version.newHtml === null &&
        version.replyHtml === null &&
        version.newPreview === null &&
        version.replyPreview === null
    );
}

export type Change =
    | { action: 'import'; email: string; input: SignatureInput }
    | { action: 'verify'; email: string; version: string }
    | { action: 'assign' | 'restore'; target: { email: string } | { group: string } }
    | { action: 'resolve'; email: string; keep: 'current' | 'baseline' }
    | { action: 'end' };

export class SignatureStore {
    private readonly db: DatabaseSync;

    constructor(
        readonly mode: Dashboard['mode'],
        file: string,
        private readonly exchangeCleared = false,
        private readonly clock: () => Date = () => new Date(),
        readonly addinOnly = false,
        private readonly formsCleared = false,
    ) {
        if (addinOnly && mode !== 'pilot')
            throw new Error('Add-in server requires a pilot database.');
        this.db = new DatabaseSync(file, { readOnly: addinOnly });
        if (addinOnly) {
            try {
                if (
                    this.db.prepare('SELECT mode FROM settings WHERE id=1').get()?.mode !== 'pilot'
                ) {
                    throw new Error('Invalid pilot database.');
                }
            } catch (error) {
                this.db.close();
                throw error;
            }
            return;
        }
        this.db.exec(`
            PRAGMA busy_timeout=3000;
            CREATE TABLE IF NOT EXISTS settings (
                id INTEGER PRIMARY KEY CHECK(id=1), mode TEXT NOT NULL, revision INTEGER NOT NULL, endedAt TEXT
            ) STRICT;
            CREATE TABLE IF NOT EXISTS accounts (
                email TEXT PRIMARY KEY, name TEXT NOT NULL, team TEXT NOT NULL, verifiedId TEXT, baselineId TEXT
            ) STRICT;
            CREATE TABLE IF NOT EXISTS versions (
                id TEXT PRIMARY KEY, email TEXT NOT NULL REFERENCES accounts(email), original TEXT NOT NULL
            ) STRICT;
            CREATE TRIGGER IF NOT EXISTS no_update BEFORE UPDATE ON versions
                BEGIN SELECT RAISE(ABORT,'Immutable version'); END;
            CREATE TRIGGER IF NOT EXISTS no_delete BEFORE DELETE ON versions
                BEGIN SELECT RAISE(ABORT,'Immutable version'); END;
            CREATE TABLE IF NOT EXISTS reviews (
                id TEXT PRIMARY KEY REFERENCES versions(id), verifiedAt TEXT NOT NULL
            ) STRICT;
            CREATE TABLE IF NOT EXISTS assignments (
                revision INTEGER NOT NULL, email TEXT NOT NULL REFERENCES accounts(email),
                baselineId TEXT NOT NULL REFERENCES versions(id), assignedAt TEXT NOT NULL,
                PRIMARY KEY(revision,email)
            ) STRICT;
        `);
        this.transaction(() => {
            const settings = this.db.prepare('SELECT mode FROM settings').get();
            if (!settings) this.initialize();
            else if (settings.mode !== mode) throw new Error('Wrong database for selected mode');
        });
    }

    close(): void {
        this.db.close();
    }

    private transaction<T>(work: () => T): T {
        this.db.exec(this.addinOnly ? 'BEGIN' : 'BEGIN IMMEDIATE');
        try {
            const result = work();
            this.db.exec('COMMIT');
            return result;
        } catch (error) {
            this.db.exec('ROLLBACK');
            throw error;
        }
    }

    private initialize(): void {
        this.db.prepare('INSERT INTO settings VALUES (1,?,0,NULL)').run(this.mode);
        const insert = this.db.prepare('INSERT INTO accounts VALUES (?,?,?,NULL,NULL)');
        if (this.mode === 'demo') {
            const now = this.clock().toISOString();
            for (const [name, alias, group, position, state] of [
                ['Jana Nováková', 'jana', 'Obchod', 'Obchodní manažerka', 'verified'],
                ['Petr Dvořák', 'petr', 'Obchod', 'Obchodní zástupce', 'verified'],
                ['Lucie Veselá', 'lucie', 'Obchod', 'Asistentka', 'pending'],
                ['Martin Černý', 'martin', 'Výroba', 'Technik', 'missing'],
                ['Eva Malá', 'eva', 'Výroba', 'Vedoucí výroby', 'verified'],
            ]) {
                const email = alias + '@example.test';
                insert.run(email, name, group);
                if (state === 'missing') continue;
                const id = this.add(
                    email,
                    {
                        source: 'demo',
                        name: 'Firemní podpis',
                        newHtml: `<p>S přáním příjemného dne</p><p><strong style="font-size:16pt;color:#12366d">${name}</strong><br>${position}</p><p><b>HAGEMANN a.s.</b><br><a href="mailto:${email}">${email}</a></p>`,
                        replyHtml: `<p>S pozdravem<br><b>${name}</b><br>HAGEMANN a.s.</p>`,
                    },
                    now,
                );
                if (state === 'verified') this.verify(email, id, now);
            }
        }
        insert.run(PILOT_EMAIL, 'Ondřej Moravec', 'Pilot');
    }

    private add(email: string, input: SignatureInput, now: string): string {
        const version = original(email, input, now);
        this.db
            .prepare('INSERT INTO versions VALUES (?,?,?)')
            .run(version.id, email, JSON.stringify(version));
        return version.id;
    }

    private verify(email: string, id: string, now: string): void {
        this.db.prepare('INSERT INTO reviews VALUES (?,?)').run(id, now);
        this.db.prepare('UPDATE accounts SET verifiedId=? WHERE email=?').run(id, email);
    }

    // Called explicitly after checking both empty variants in Outlook. This
    // exception is never available to the regular signature import workflow.
    registerEmptyForms(): void {
        if (this.mode !== 'pilot' || this.addinOnly)
            throw new Problem(403, 'Registrace vyžaduje zapisovatelnou pilotní databázi.');
        this.transaction(() => {
            const existing = this.accounts().filter(
                (account) => account.email.toLowerCase() === FORMS_EMAIL,
            );
            if (existing.length) {
                if (existing.length !== 1 || !verifiedEmptyForms(existing[0]))
                    throw new Problem(409, 'Původní stav účtu Formuláře nelze potvrdit.');
                return;
            }
            const now = this.clock().toISOString();
            this.db
                .prepare('INSERT INTO accounts VALUES (?,?,?,NULL,NULL)')
                .run(FORMS_EMAIL, formsName, formsGroup);
            const id = this.add(FORMS_EMAIL, formsOriginal, now);
            this.verify(FORMS_EMAIL, id, now);
            this.db.exec('UPDATE settings SET revision=revision+1');
        });
    }

    private accounts(): StoredAccount[] {
        const rows = this.db
            .prepare(
                'SELECT email,name,team AS "group",verifiedId,baselineId FROM accounts ORDER BY rowid',
            )
            .all() as unknown as Row[];
        const versions = this.db.prepare(
            'SELECT id,original,verifiedAt FROM versions LEFT JOIN reviews USING(id) WHERE email=? ORDER BY versions.rowid',
        );
        return rows.map((row) => {
            const history = versions.all(row.email).map((value): SignatureVersion => {
                const record = JSON.parse(String(value.original)) as Original;
                if (value.id !== record.id || digest(row.email, record) !== record.digest)
                    throw new Error('Signature integrity check failed');
                return { ...record, verifiedAt: value.verifiedAt as string | null };
            });
            return { ...row, versions: history };
        });
    }

    private campaignAllowed(account: StoredAccount): boolean {
        if (account.email === FORMS_EMAIL)
            return this.mode === 'pilot' && this.formsCleared && verifiedEmptyForms(account);
        return this.mode === 'demo'
            ? account.email !== PILOT_EMAIL
            : account.email === PILOT_EMAIL && this.exchangeCleared;
    }

    private snapshot(now: string): Dashboard {
        const settings = this.db
            .prepare('SELECT mode, revision, endedAt FROM settings')
            .get() as unknown as Settings;
        // An exclusive deadline also applies on the first request after a server restart.
        if (!settings.endedAt && Date.parse(now) >= Date.parse(PF_END)) {
            if (!this.addinOnly) {
                this.end(PF_END);
                settings.revision++;
            }
            settings.endedAt = PF_END;
        }
        const accounts = this.accounts().map((row): Account => {
            const last = row.versions.at(-1);
            const status = !last ? 'missing' : last.verifiedAt ? 'verified' : 'pending';
            return {
                ...row,
                status,
                conflict: !!row.baselineId && row.baselineId !== row.verifiedId,
                eligible:
                    this.campaignAllowed(row) &&
                    status === 'verified' &&
                    !!row.verifiedId &&
                    !row.baselineId &&
                    !settings.endedAt,
            };
        });
        return {
            accounts,
            mode: this.mode,
            revision: settings.revision,
            campaign: {
                active: !settings.endedAt,
                endedAt: settings.endedAt,
                endsAt: PF_END,
                exchangeCleared: this.exchangeCleared,
            },
        };
    }

    dashboard(): Dashboard {
        return this.transaction(() => this.snapshot(this.clock().toISOString()));
    }

    signature(email: string, mode: Mode): string | null {
        const state = this.dashboard();
        const account = state.accounts.find((a) => a.email === email);
        if (!account || !account.verifiedId) return null;
        if (email === FORMS_EMAIL)
            return state.campaign.active && account.baselineId && this.campaignAllowed(account)
                ? PF_HTML
                : null;
        const id = account.baselineId ?? account.verifiedId;
        const version = account.versions.find((v) => v.id === id && v.verifiedAt);
        if (!version) return null;
        const fragment = mode === 'new' ? version.newPreview : version.replyPreview;
        if (!fragment) return null;
        const pf =
            account.baselineId &&
            state.campaign.active &&
            (this.mode === 'demo' || this.exchangeCleared);
        return pf ? fragment + PF_HTML : fragment;
    }

    private end(now: string): void {
        this.db.prepare('UPDATE settings SET endedAt=?, revision=revision+1').run(now);
        // Keep unresolved baselines pinned, but never render PF after the campaign.
        this.db.exec('UPDATE accounts SET baselineId=NULL WHERE baselineId=verifiedId');
    }

    change(revision: unknown, change: Change): Dashboard {
        if (this.addinOnly) throw new Problem(403, 'Služba doplňku má přístup jen pro čtení.');
        return this.transaction(() => {
            const now = this.clock().toISOString();
            const state = this.snapshot(now);
            if (revision !== state.revision)
                throw new Problem(
                    409,
                    'Přehled se změnil. Obnovte ho a zkontrolujte aktuální verzi.',
                );
            if (change.action === 'end') {
                if (!state.campaign.active) throw new Problem(409, 'Kampaň už skončila.');
                this.end(now);
                return this.snapshot(now);
            }
            if ('target' in change) {
                const { target } = change;
                const members = state.accounts.filter((a) =>
                    'email' in target ? a.email === target.email : a.group === target.group,
                );
                if (!members.length) throw new Problem(404, 'Účet nebo skupina neexistuje.');
                let applied = 0;
                for (const member of members) {
                    if (change.action === 'assign') {
                        if (!member.eligible || !member.verifiedId) continue;
                        this.db
                            .prepare('INSERT INTO assignments VALUES (?,?,?,?)')
                            .run(revision + 1, member.email, member.verifiedId, now);
                        this.db
                            .prepare('UPDATE accounts SET baselineId=verifiedId WHERE email=?')
                            .run(member.email);
                    } else {
                        if (!member.baselineId || member.conflict) continue;
                        this.db
                            .prepare('UPDATE accounts SET baselineId=NULL WHERE email=?')
                            .run(member.email);
                    }
                    applied++;
                }
                if (!applied)
                    throw new Problem(
                        409,
                        'Žádný účet nesplňuje podmínky akce. Zkontrolujte ověření, překryv s Exchange a konflikty.',
                    );
            } else {
                const account = state.accounts.find((a) => a.email === change.email);
                if (!account) throw new Problem(404, 'Účet neexistuje.');
                const { email } = account;
                if (email === FORMS_EMAIL)
                    throw new Problem(403, 'Ověřený prázdný podpis účtu Formuláře nelze měnit.');
                if (this.mode === 'demo' && email === PILOT_EMAIL)
                    throw new Problem(403, 'Pilotní účet je v ukázce uzamčený.');
                if (change.action === 'import') this.add(email, change.input, now);
                else if (change.action === 'verify') {
                    const last = account.versions.at(-1);
                    if (!last || last.id !== change.version || last.verifiedAt)
                        throw new Problem(
                            409,
                            'Ověřit lze jen poslední neověřenou verzi tohoto účtu.',
                        );
                    this.verify(email, last.id, now);
                } else {
                    if (!account.conflict) throw new Problem(409, 'Účet nemá konflikt.');
                    const keep =
                        change.keep === 'baseline' ? account.baselineId : account.verifiedId;
                    this.db
                        .prepare('UPDATE accounts SET verifiedId=?,baselineId=NULL WHERE email=?')
                        .run(keep, email);
                }
            }
            this.db.exec('UPDATE settings SET revision=revision+1');
            return this.snapshot(now);
        });
    }
}
