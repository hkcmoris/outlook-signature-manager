import { deepStrictEqual, ok, strictEqual } from 'node:assert/strict';
import { mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { test, type TestContext } from 'node:test';
import { FORMS_EMAIL, LUCIE_EMAIL, PILOT_EMAIL } from '@outlook-signature-manager/shared';
import { groupReader, readArchive } from '../src/roaming/archive.js';
import { groupSync } from '../src/roaming/sync.js';
import { groupId } from '../src/signatures/directory.js';

const user = 'employee@hagemann.cz';
const id = '11111111-2222-3333-4444-555555555555';
const second = '11111111-2222-3333-4444-555555555556';
const other = '11111111-2222-3333-4444-555555555557';
const forms = '11111111-2222-3333-4444-555555555558';
const pilot = '11111111-2222-3333-4444-555555555559';
const sample = {
    newMessage: 'Test',
    replyAndForward: '',
    signatures: [{ name: 'Test', html: '<b>Example</b>', text: 'Example' }],
};

function setup(t: TestContext) {
    const dir = mkdtempSync(join(tmpdir(), 'roaming-group-'));
    t.after(() => rmSync(dir, { recursive: true, force: true }));
    let time = Date.now();
    const clock = () => time;
    const advance = (ms: number) => {
        time += ms;
    };
    function roster(oid: string | null = id, includeForms = false) {
        const members = [
            { oid: pilot, email: PILOT_EMAIL, name: 'Pilot', inGroup: true },
            { oid: forms, email: FORMS_EMAIL, name: 'Forms', inGroup: includeForms },
            { oid: second, email: LUCIE_EMAIL, name: 'Former trial', inGroup: true },
            ...(oid ? [{ oid, email: user, name: 'Employee', inGroup: true }] : []),
        ];
        writeFileSync(
            join(dir, 'roster.json'),
            JSON.stringify({
                groupId,
                syncedAt: new Date(time).toISOString(),
                memberCount: members.filter((m) => m.inGroup).length,
                members,
            }),
        );
    }
    roster();
    return { dir, clock, advance, roster, reader: groupReader(dir, dir, clock) };
}

void test('only current direct members get a digest, and only the latest bound content is readable', async (t) => {
    const { dir, clock, advance, roster, reader } = setup(t);
    const calls: string[] = [];
    let current = sample;
    const sync = groupSync(
        dir,
        dir,
        () => Promise.resolve('delegated'),
        (address) => {
            calls.push(address);
            return Promise.resolve(current);
        },
        clock,
    );
    strictEqual(reader.list().get(user)?.state, 'waiting');
    strictEqual(reader.list().has(FORMS_EMAIL), false);
    await sync('test', forms, FORMS_EMAIL);
    await sync('test', other, user);
    deepStrictEqual(calls, []);
    await Promise.all([
        sync('test', id, user),
        sync('test', id, user),
        sync('test', second, LUCIE_EMAIL),
    ]);
    deepStrictEqual(calls, [user, LUCIE_EMAIL]);
    const first = reader.list().get(user)!;
    ok(first.detailDigest);
    strictEqual(first.automatic, true);
    strictEqual(first.snapshot, null);
    strictEqual(reader.detail(first.detailDigest)?.signatures[0].text, 'Example');
    strictEqual(reader.detail(first.detailDigest)?.replyAndForward, '');
    advance(899999);
    await sync('test', id, user);
    strictEqual(calls.length, 2);
    advance(1);
    current = { ...sample, replyAndForward: 'Test' };
    await sync('test', id, user);
    await sync('test', second, LUCIE_EMAIL);
    strictEqual(calls.length, 4);
    strictEqual(reader.detail(first.detailDigest), undefined);
    const updated = reader.list().get(user)?.detailDigest;
    ok(updated);
    strictEqual(reader.detail(updated)?.replyAndForward, 'Test');
    roster(other, true);
    strictEqual(reader.detail(updated), undefined);
    strictEqual(reader.list().get(user)?.state, 'waiting');
    await sync('test', id, user);
    strictEqual(calls.length, 4);
    await sync('test', other, user);
    await sync('test', forms, FORMS_EMAIL);
    deepStrictEqual(calls.slice(-2), [user, FORMS_EMAIL]);
    const hash = reader.list().get(user)?.detailDigest;
    ok(hash && hash !== updated);
    advance(90 * 60000);
    await sync('test', other, user);
    strictEqual(reader.list().size, 0);
    strictEqual(reader.detail(hash), undefined);
    strictEqual(calls.length, 6);
});

void test('withdrawn membership cancels a pending exchange or response and errors preserve the last backup', async (t) => {
    const { dir, clock, advance, roster, reader } = setup(t);
    let step = 0;
    let reads = 0;
    const sync = groupSync(
        dir,
        dir,
        () => {
            if (++step === 1) roster(null);
            return Promise.resolve('delegated');
        },
        () => {
            if (++reads === 1) roster(null);
            if (reads === 3) return Promise.reject(new Error('unavailable'));
            return Promise.resolve(sample);
        },
        clock,
    );
    for (let i = 0; i < 2; i++) {
        roster();
        await sync('test', id, user);
        strictEqual(readArchive({ directory: dir, oid: id, email: user }).state, 'waiting');
        strictEqual(reads, i);
        advance(60000);
    }
    roster();
    await sync('test', id, user);
    const original = reader.list().get(user)!;
    ok(original.detailDigest);
    advance(900000);
    await sync('test', id, user);
    const failed = reader.list().get(user)!;
    strictEqual(failed.state, 'error');
    strictEqual(failed.detailDigest, original.detailDigest);
    strictEqual(failed.syncedAt, original.syncedAt);
    strictEqual(reader.detail(original.detailDigest)?.signatures[0].text, 'Example');
    advance(60000);
    await sync('test', id, user);
    strictEqual(reader.list().get(user)?.state, 'ok');
});
