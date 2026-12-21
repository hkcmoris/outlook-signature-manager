import { deepStrictEqual, ok, strictEqual, throws } from 'node:assert/strict';
import { mkdtempSync, readFileSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { DatabaseSync } from 'node:sqlite';
import { test, type TestContext } from 'node:test';
import { LUCIE_EMAIL, PILOT_EMAIL } from '@outlook-signature-manager/shared';
import { readArchive, recordAttempt } from '../src/roaming/archive.js';
import { ConsentRequired } from '../src/roaming/obo.js';
import { readRoaming } from '../src/roaming/ows.js';
import { roamingSync } from '../src/roaming/sync.js';

const oid = '11111111-2222-3333-4444-555555555555';
const data = {
    newMessage: 'OM',
    replyAndForward: 'PF26',
    signatures: [
        {
            name: 'OM',
            html: '<div onclick="danger()">Original</div>',
            text: 'Original',
            rtf: 'raw RTF',
        },
        {
            name: 'PF26',
            html: '<img src="data:image/gif;base64,' + 'A'.repeat(312_000) + '">',
            text: 'PF',
        },
    ],
};

function setup(t: TestContext) {
    const directory = mkdtempSync(join(tmpdir(), 'roaming-test-'));
    t.after(() => rmSync(directory, { recursive: true, force: true }));
    return {
        archive: { directory, oid, email: PILOT_EMAIL } as const,
        file: join(directory, 'roaming.sqlite'),
    };
}

void test('failed Outlook read archives only a fixed code and no partial signature', async (t) => {
    const { archive, file } = setup(t);
    const sync = roamingSync(
        archive,
        () => Promise.resolve('secret-token'),
        (token) => readRoaming(token, () => Promise.resolve(new Response('private payload'))),
    );
    await sync('private-assertion', oid);
    const db = new DatabaseSync(file, { readOnly: true });
    try {
        strictEqual(db.prepare('SELECT reason FROM status').get()?.reason, 'outlook-response');
        strictEqual(db.prepare('SELECT COUNT(*) AS n FROM snapshots').get()?.n, 0);
    } finally {
        db.close();
    }
});

void test('only the pilot can sync, coalescing concurrent requests and retaining changed originals', async (t) => {
    const { archive, file } = setup(t);
    let now = Date.parse('2026-12-17T10:00:00Z');
    let calls = 0;
    const sync = roamingSync(
        archive,
        (value) => {
            strictEqual(value, 'test-assertion');
            calls++;
            return Promise.resolve('test-delegated');
        },
        (token) => {
            strictEqual(token, 'test-delegated');
            return Promise.resolve(calls === 3 ? { ...data, replyAndForward: 'OM' } : data);
        },
        () => now,
    );
    await sync('test-assertion', 'other');
    strictEqual(readArchive(archive).state, 'waiting');
    strictEqual(calls, 0);
    const launch = () => sync('test-assertion', oid);
    await Promise.all([launch(), launch()]);
    const first = readArchive(archive);
    strictEqual(first.state, 'ok');
    ok(first.snapshot);
    strictEqual(first.snapshot.newMessage, 'OM');
    strictEqual(first.snapshot.replyAndForward, 'PF26');
    deepStrictEqual(first.snapshot.signatures[0], {
        name: 'OM',
        text: 'Original',
        preview: '<div>Original</div>',
        formats: ['htm', 'txt', 'rtf'],
    });
    ok(first.snapshot.signatures[1].preview.length > 300_000);
    strictEqual(readArchive({ ...archive, oid: 'other' }).snapshot, null);
    now += 899_999;
    await launch();
    strictEqual(calls, 1);
    now++;
    await launch();
    const same = readArchive(archive);
    deepStrictEqual(same.snapshot, first.snapshot);
    strictEqual(same.syncedAt, new Date(now).toISOString());
    now += 900_000;
    await launch();
    strictEqual(readArchive(archive).snapshot?.replyAndForward, 'OM');
    const db = new DatabaseSync(file);
    try {
        const rows = db.prepare('select oid,email,original from snapshots order by rowid').all();
        strictEqual(rows.length, 2);
        strictEqual(rows[0].oid, oid);
        strictEqual(rows[0].email, PILOT_EMAIL);
        deepStrictEqual(JSON.parse(String(rows[0].original)), data);
        throws(() => db.exec("UPDATE snapshots SET original='changed'"), /Immutable/);
        throws(() => db.exec('DELETE FROM snapshots'), /Immutable/);
        db.exec("DROP TRIGGER no_update; UPDATE snapshots SET original='changed'");
        throws(() => readArchive(archive), /Invalid roaming/);
    } finally {
        db.close();
    }
    const bytes = readFileSync(file);
    ok(!bytes.includes('test-assertion') && !bytes.includes('test-delegated'));
});

void test('consent and provider failures never leak secrets or discard a good copy', async (t) => {
    const { archive, file } = setup(t);
    let now = Date.now();
    let calls = 0;
    const sync = roamingSync(
        archive,
        () => {
            if (++calls === 1) throw new ConsentRequired('AADSTS65001');
            return Promise.resolve('test-delegated');
        },
        () => {
            if (calls === 3) throw new Error('test-upstream-secret');
            return Promise.resolve(data);
        },
        () => now,
    );
    const launch = () => sync('test-assertion', oid);
    await launch();
    strictEqual(readArchive(archive).state, 'consent');
    strictEqual(readArchive(archive).snapshot, null);
    now += 59_999;
    await launch();
    strictEqual(calls, 1);
    now++;
    await launch();
    const previous = readArchive(archive);
    strictEqual(previous.state, 'ok');
    now += 900_000;
    await launch();
    const after = readArchive(archive);
    strictEqual(after.state, 'error');
    strictEqual(after.syncedAt, previous.syncedAt);
    deepStrictEqual(after.snapshot, previous.snapshot);
    ok(!readFileSync(file).includes('test-upstream-secret'));
});

void test('refuses to create an archive inside the project', () => {
    throws(
        () =>
            recordAttempt({ directory: process.cwd(), oid, email: PILOT_EMAIL }, '', '', {
                state: 'ok',
                data,
            }),
        /outside the repository/,
    );
});

void test('one explicit retry archives only the exact consent denial and preserves existing backups', async (t) => {
    const tool = new URL('../../../scripts/rearm-lucie-trial.mjs', import.meta.url);
    const { rearm } = (await import(tool.href)) as {
        rearm: (folder: string, address: string, id: string, time: string) => void;
    };
    const { archive, file } = setup(t);
    const trial = {
        ...archive,
        email: LUCIE_EMAIL,
        oid: '22222222-2222-2222-2222-222222222222',
        roster: archive.directory,
        until: Date.now() + 60_000,
    } as const;
    const at = new Date().toISOString();
    const denied = { state: 'consent', reason: 'AADSTS65001' } as const;
    recordAttempt(archive, at, at, { state: 'ok', data });
    const saved = readArchive(archive);
    recordAttempt(trial, at, at, denied);
    const retry = () => rearm(archive.directory, trial.email, trial.oid, at);
    throws(() => rearm(archive.directory, PILOT_EMAIL, trial.oid, at));
    throws(() => rearm(archive.directory, trial.email, archive.oid, at));
    throws(() => rearm(archive.directory, trial.email, trial.oid, new Date(0).toISOString()));
    strictEqual(readArchive(trial).state, 'consent');
    retry();
    strictEqual(readArchive(trial).state, 'waiting');
    const db = new DatabaseSync(file);
    try {
        const row = db.prepare('SELECT * FROM lucie_trial_history').get();
        strictEqual(row?.attempted, at);
        strictEqual(row?.reason, denied.reason);
        strictEqual(row?.oid, trial.oid);
        throws(() => db.exec('DELETE FROM lucie_trial_history'), /Immutable/);
    } finally {
        db.close();
    }
    recordAttempt(trial, at, at, denied);
    throws(retry);
    strictEqual(readArchive(trial).state, 'consent');
    deepStrictEqual(readArchive(archive), saved);
});

void test('separates snapshots and default choices by address as well as object ID', (t) => {
    const { archive } = setup(t);
    const other = {
        ...archive,
        email: LUCIE_EMAIL,
        roster: archive.directory,
        until: Date.now() + 60_000,
    } as const;
    const at = new Date().toISOString();
    recordAttempt(archive, at, at, { state: 'ok', data });
    strictEqual(readArchive(other).snapshot, null);
    recordAttempt(other, at, at, {
        state: 'ok',
        data: {
            newMessage: 'LK',
            replyAndForward: '',
            signatures: [{ name: 'LK', html: '<b>Test</b>', text: 'Test' }],
        },
    });
    strictEqual(readArchive(archive).snapshot?.newMessage, 'OM');
    strictEqual(readArchive(other).snapshot?.newMessage, 'LK');
    strictEqual(readArchive(other).snapshot?.replyAndForward, '');
    strictEqual(readArchive(other).snapshot?.signatures[0].preview, '<b>Test</b>');
});
