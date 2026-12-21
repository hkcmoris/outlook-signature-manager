import { deepStrictEqual, ok, strictEqual, throws } from 'node:assert/strict';
import { existsSync, mkdirSync, mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { DatabaseSync } from 'node:sqlite';
import { test, type TestContext } from 'node:test';
import { FORMS_EMAIL, PILOT_EMAIL } from '@outlook-signature-manager/shared';
import {
    currentMember,
    groupMembers,
    MailboxDirectory,
    validRoster,
} from '../src/signatures/directory.js';
import { SignatureStore } from '../src/signatures/store.js';
import { archiveName, importBackup, readBackups } from '../src/admin/backups.js';

const start = Date.parse('2026-12-16T15:00:00Z');
const iso = (ms: number) => new Date(ms).toISOString();
const empty = { automaticAt: null, manualAt: null };
function member(id: number, email = `person${id}@example.test`) {
    return {
        email,
        oid: 'deadbeef-0000-0000-0000-' + String(id).padStart(12, '0'),
        name: `Příjmení ${id}`,
    };
}
const pilot = member(1, PILOT_EMAIL);
const forms = member(2, FORMS_EMAIL);
const person = member(3);

function snapshot(members = [pilot, forms, person], syncedAt = iso(start)) {
    return {
        groupId: 'b89379eb-5b3f-48af-8ea9-369be44d83f6',
        syncedAt,
        memberCount: members.length - 1,
        members,
    };
}

function fixture(t: TestContext, withBackups = false) {
    const folder = mkdtempSync(join(tmpdir(), 'mailbox-directory-'));
    mkdirSync(join(folder, 'activity'));
    const file = join(folder, 'roster.json');
    const activity = join(folder, 'activity', 'activity.sqlite');
    const store = new SignatureStore('pilot', ':memory:', true, () => new Date(start));
    store.registerEmptyForms();
    const time = { now: start };
    const clock = () => time.now;
    const reader = new MailboxDirectory(
        folder,
        'reader',
        clock,
        withBackups ? readBackups(join(folder, archiveName)) : undefined,
    );
    let service: MailboxDirectory | undefined;
    t.after(() => {
        service?.close();
        reader.close();
        store.close();
        rmSync(folder, { recursive: true, force: true });
    });
    function writer() {
        service ??= new MailboxDirectory(folder, 'writer', clock);
        return service;
    }
    const publish = (data = snapshot()) => writeFileSync(file, JSON.stringify(data));
    const dashboard = () => reader.present(store.dashboard());
    const status = (email = person.email) =>
        dashboard().accounts.find((a) => a.email === email)?.activity;
    return { store, writer, reader, time, publish, dashboard, status, file, activity, folder };
}

void test('an offline backup is bound to the exact member, remains pending and can never be served', (t) => {
    const { folder, store, publish, time, writer, reader: admin } = fixture(t, true);
    const archive = join(folder, archiveName);
    const before = store.dashboard();
    const check = () =>
        admin.present(store.dashboard()).accounts.find((a) => a.email === person.email);
    const input = {
        ...person,
        source: 'web',
        name: 'Podpis',
        newHtml:
            '<p onclick="bad()">Jana<a href="mailto:test@example.test">E-mail</a><img src="data:image/png;base64,AAAA"></p>',
        replyHtml: null,
    };
    publish();
    const service = writer();
    service.record(person.oid, person.email, 'auto');
    strictEqual(check()?.backupUnavailable, true);
    strictEqual(existsSync(archive), false);
    for (const bad of [
        pilot,
        forms,
        { oid: pilot.oid },
        { email: 'unknown@example.test' },
        { oid: '' },
        { newHtml: '<img src="https://hagemann.cz/pf/pf.gif">' },
        { source: 'edit' },
    ])
        throws(() => importBackup(archive, folder, { ...input, ...bad }, start));
    strictEqual(existsSync(archive), false);
    const first = importBackup(archive, folder, input, start);
    strictEqual(importBackup(archive, folder, input, start + 1), first);
    importBackup(archive, folder, { ...input, replyHtml: '<p>Odpověď</p>' }, start + 2);
    const account = check()!;
    strictEqual(account.activity?.automaticAt, iso(start));
    strictEqual(account.versions.length, 2);
    strictEqual(account.versions[0].newHtml, input.newHtml);
    strictEqual(account.versions[0].replyHtml, null);
    ok(account.versions[0].newPreview?.includes('mailto:test@example.test'));
    ok(account.versions[0].newPreview?.includes('data:image/png;base64,AAAA'));
    ok(!account.versions[0].newPreview?.includes('onclick'));
    strictEqual(account.versions[1].replyPreview, '<p>Odpověď</p>');
    strictEqual(account.status, 'pending');
    strictEqual(account.eligible, false);
    strictEqual(account.directoryOnly, true);
    strictEqual(account.verifiedId, null);
    ok(!JSON.stringify(account).includes(person.oid));
    throws(() =>
        store.change(before.revision, { action: 'verify', email: person.email, version: first }),
    );
    strictEqual(store.signature(person.email, 'new'), null);
    deepStrictEqual(store.dashboard(), before);
    const db = new DatabaseSync(archive);
    try {
        throws(() => db.exec("UPDATE backups SET original='x'"), /Immutable/);
        throws(() => db.exec('DELETE FROM backups'), /Immutable/);
    } finally {
        db.close();
    }
    publish(snapshot([pilot, forms, member(7, person.email)]));
    deepStrictEqual(check()?.versions, []);
    throws(() => importBackup(archive, folder, input, start));
    publish();
    time.now += 90 * 60_000;
    strictEqual(check()?.backupUnavailable, true);
    deepStrictEqual(check()?.versions, []);
    throws(() => importBackup(archive, folder, input, time.now));
    time.now = start;
    strictEqual(check()?.versions.length, 2);
});

void test('the group and both direct assignments form one list without changing signature data', (t) => {
    const { store, reader, publish, dashboard, writer } = fixture(t);
    const original = store.dashboard();
    const others = Array.from({ length: 35 }, (_, i) => member(i + 3));
    publish(snapshot([pilot, forms, ...others]));
    writer();
    const state = dashboard();
    strictEqual(state.accounts.length, 37);
    deepStrictEqual(state.directory, { syncedAt: iso(start), stale: false, memberCount: 36 });
    for (const [i, account] of original.accounts.entries()) {
        deepStrictEqual(state.accounts[i], { ...account, activity: empty });
    }
    for (const account of state.accounts.slice(2)) {
        strictEqual(account.directoryOnly, true);
        strictEqual(account.group, 'Podpisy HAGEMANN');
        strictEqual(account.eligible, false);
        strictEqual(account.status, 'missing');
        deepStrictEqual(account.versions, []);
        deepStrictEqual(account.activity, empty);
    }
    ok(!JSON.stringify(state).includes('deadbeef'));
    throws(() =>
        store.change(state.revision, { action: 'assign', target: { email: person.email } }),
    );
    strictEqual(store.signature(person.email, 'new'), null);
    deepStrictEqual(store.dashboard(), original);
    const demo = { ...original, mode: 'demo' as const };
    strictEqual(reader.present(demo), demo);
});

void test('only matching mailbox identities produce independent durable manual and automatic evidence', (t) => {
    const { reader, writer, time, publish, status } = fixture(t);
    publish();
    const service = writer();
    reader.record(person.oid, person.email, 'auto');
    service.record(pilot.oid, person.email, 'auto');
    service.record(person.oid, forms.email, 'auto');
    service.record(person.oid, person.email, 'other' as 'manual');
    deepStrictEqual(status(), empty);
    deepStrictEqual(status(forms.email), empty);
    service.record(person.oid, person.email, 'manual');
    deepStrictEqual(status(), { automaticAt: null, manualAt: iso(start) });
    time.now += 500;
    service.record(person.oid, person.email, 'auto');
    time.now += 500;
    service.record(person.oid, person.email, 'auto');
    service.close();
    reader.close();
    deepStrictEqual(status(), { automaticAt: iso(time.now), manualAt: iso(start) });
    deepStrictEqual(status(pilot.email), empty);
});

void test('removals and identity changes never transfer activity to a different mailbox', (t) => {
    const { writer, publish, status, dashboard } = fixture(t);
    const service = writer();
    publish();
    service.record(person.oid, person.email, 'auto');
    deepStrictEqual(status(), { automaticAt: iso(start), manualAt: null });
    publish(snapshot([pilot, forms]));
    strictEqual(dashboard().accounts.length, 2);
    service.record(person.oid, person.email, 'manual');
    const renamed = member(3, 'renamed@example.test');
    publish(snapshot([pilot, forms, member(4, person.email), renamed]));
    deepStrictEqual(status(), empty);
    deepStrictEqual(status(renamed.email), empty);
    publish();
    strictEqual(status()?.manualAt, null);
});

void test('both direct assignments remain distinct when the group is empty', (t) => {
    const { writer, publish, dashboard, status } = fixture(t);
    publish({ ...snapshot([pilot, forms]), memberCount: 0 });
    const service = writer();
    service.record(pilot.oid, forms.email, 'auto');
    service.record(forms.oid, pilot.email, 'manual');
    deepStrictEqual(status(pilot.email), empty);
    deepStrictEqual(status(forms.email), empty);
    service.record(pilot.oid, pilot.email, 'auto');
    service.record(forms.oid, forms.email, 'manual');
    deepStrictEqual(status(pilot.email), { automaticAt: iso(start), manualAt: null });
    deepStrictEqual(status(forms.email), { automaticAt: null, manualAt: iso(start) });
    strictEqual(dashboard().accounts.length, 2);
    strictEqual(dashboard().directory?.memberCount, 0);
});

void test('group authorization requires a fresh, complete roster with explicit membership', (t) => {
    const { folder, file, publish, dashboard } = fixture(t);
    publish();
    strictEqual(dashboard().accounts.length, 3);
    strictEqual(currentMember(folder, start, person.email, person.oid), true);
    strictEqual(groupMembers(folder, start), undefined);

    const a = { ...pilot, inGroup: true };
    const b = { ...forms, inGroup: false };
    const c = { ...person, inGroup: true };
    const valid = snapshot([a, b, c]);
    publish(valid);
    strictEqual(dashboard().directory?.stale, false);
    strictEqual(groupMembers(folder, start + 90 * 60_000 - 1)?.get(person.email)?.oid, person.oid);
    strictEqual(groupMembers(folder, start + 90 * 60_000), undefined);
    for (const invalid of [
        { ...valid, memberCount: 1 },
        { ...valid, memberCount: 3 },
        { ...valid, members: [a, forms, c] },
        { ...valid, members: [a, b, { ...c, inGroup: 'true' }] },
        { ...valid, members: [a, { ...b, inGroup: true }, { ...c, inGroup: false }] },
    ]) {
        writeFileSync(file, JSON.stringify(invalid));
        strictEqual(validRoster(invalid, start), false);
        strictEqual(groupMembers(folder, start), undefined);
        strictEqual(dashboard().directory?.stale, true);
    }
    writeFileSync(file, '{');
    strictEqual(groupMembers(folder, start), undefined);
});

void test('stale snapshots are flagged at 90 minutes and stop recording after 24 hours', (t) => {
    const { writer, publish, time, dashboard, status } = fixture(t);
    publish();
    const service = writer();
    time.now += 90 * 60_000;
    strictEqual(dashboard().directory?.stale, true);
    service.record(person.oid, person.email, 'auto');
    const previous = iso(time.now);
    time.now = start + 24 * 60 * 60_000 + 1;
    service.record(person.oid, person.email, 'manual');
    deepStrictEqual(status(), { automaticAt: previous, manualAt: null });
    strictEqual(status(forms.email), null);
    publish(snapshot(undefined, iso(time.now)));
    strictEqual(dashboard().directory?.stale, false);
    deepStrictEqual(status(forms.email), empty);
});

void test('invalid snapshots never replace the last complete view or accept a new signal', (t) => {
    const { writer, publish, status, dashboard, file } = fixture(t);
    const service = writer();
    deepStrictEqual(dashboard().directory, { stale: true, syncedAt: null, memberCount: 0 });
    publish();
    deepStrictEqual(status(), empty);
    for (const bad of [
        null,
        { ...snapshot(), groupId: pilot.oid },
        { ...snapshot(), memberCount: 10 },
        snapshot([pilot, person]),
        snapshot([pilot, forms, member(3, forms.email)]),
        snapshot([pilot, forms, member(2)]),
        snapshot([pilot, forms, member(3, 'NO@EXAMPLE.TEST')]),
        snapshot([pilot, forms, { ...person, name: '' }]),
        snapshot([pilot, forms, { ...person, oid: 'invalid' }]),
        snapshot(undefined, '2026-11-31T12:00:00Z'),
        snapshot(undefined, iso(start + 300_000)),
    ])
        strictEqual(validRoster(bad, start), false);
    writeFileSync(file, '{');
    service.record(person.oid, person.email, 'auto');
    deepStrictEqual(dashboard().directory, { stale: true, syncedAt: iso(start), memberCount: 2 });
    strictEqual(dashboard().accounts.length, 3);
    strictEqual(status(), null);
    publish();
    deepStrictEqual(status(), empty);
});

void test('readers do not create the activity file and a lock does not break service', (t) => {
    const { writer, publish, status, activity } = fixture(t);
    publish();
    strictEqual(status(), null);
    strictEqual(existsSync(activity), false);
    const service = writer();
    deepStrictEqual(status(), empty);
    const lock = new DatabaseSync(activity);
    try {
        lock.exec('BEGIN EXCLUSIVE');
        service.record(person.oid, person.email, 'manual');
        strictEqual(status(), null);
    } finally {
        lock.close();
    }
    service.record(person.oid, person.email, 'auto');
    deepStrictEqual(status(), { automaticAt: iso(start), manualAt: null });
});
