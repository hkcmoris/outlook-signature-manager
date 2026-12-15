import { deepStrictEqual, doesNotMatch, match, ok, strictEqual, throws } from 'node:assert/strict';
import { mkdtempSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { DatabaseSync } from 'node:sqlite';
import { test } from 'node:test';
import {
    PF_END,
    PF_HTML,
    PILOT_EMAIL,
    type SignatureInput,
} from '@outlook-signature-manager/shared';
import { inputFrom, Problem } from '../src/signatures/html.js';
import { SignatureStore } from '../src/signatures/store.js';

const before = () => new Date('2027-01-09T22:59:59.999Z');
const email = PILOT_EMAIL;
const target = { email };
const input: SignatureInput = {
    source: 'web',
    name: 'Test',
    newHtml: '<p>New</p>',
    replyHtml: '<b>Reply</b>',
};

function reviewed(store: SignatureStore, version: SignatureInput = input) {
    const pending = store.change(store.dashboard().revision, {
        action: 'import',
        email,
        input: version,
    });
    const account = pending.accounts[0];
    strictEqual(account.status, 'pending');
    const id = account.versions.at(-1)!.id;
    return store.change(pending.revision, { action: 'verify', email, version: id });
}

void test('Prague midnight, restart and clock rollback preserve the exact original for both modes', (t) => {
    const temp = mkdtempSync(join(tmpdir(), 'signature-mvp-'));
    const path = join(temp, 'test.sqlite');
    let now = before();
    let store = new SignatureStore('pilot', path, true, () => now);
    t.after(() => {
        store.close();
        rmSync(temp, { recursive: true, force: true });
    });
    const approved = reviewed(store);
    const assigned = store.change(approved.revision, { action: 'assign', target });
    strictEqual(assigned.accounts[0].baselineId, approved.accounts[0].verifiedId);
    strictEqual(store.signature(email, 'new'), input.newHtml + PF_HTML);
    strictEqual(store.signature(email, 'reply'), input.replyHtml + PF_HTML);
    strictEqual(store.signature(email, 'new'), input.newHtml + PF_HTML);
    match(PF_HTML, /<img src="https:\/\/hagemann\.cz\/pf\/pf.gif" width="600" height="240"/);
    doesNotMatch(PF_HTML, /<a\b/);
    store.close();
    now = new Date('2027-01-09T23:00:00Z');
    strictEqual(
        new Intl.DateTimeFormat('sv-SE', {
            timeZone: 'Europe/Prague',
            dateStyle: 'short',
            timeStyle: 'short',
        }).format(now),
        '2027-01-10 00:00',
    );
    store = new SignatureStore('pilot', path, true, () => now);
    strictEqual(store.signature(email, 'new'), input.newHtml);
    strictEqual(store.signature(email, 'reply'), input.replyHtml);
    now = before();
    const ended = store.dashboard();
    strictEqual(ended.campaign.endedAt, PF_END);
    strictEqual(ended.campaign.active, false);
    strictEqual(ended.accounts[0].baselineId, null);
    deepStrictEqual(ended.accounts[0].versions, approved.accounts[0].versions);
    throws(() => store.change(ended.revision, { action: 'assign', target }), Problem);
    const db = new DatabaseSync(path);
    try {
        throws(() => db.exec("UPDATE versions SET original='changed'"), /Immutable/);
        throws(() => db.exec('DELETE FROM versions'), /Immutable/);
        strictEqual(
            db.prepare('SELECT baselineId FROM assignments').get()?.baselineId,
            approved.accounts[0].verifiedId,
        );
    } finally {
        db.close();
    }
});

void test('demo group skips pending/missing and locked pilot, one and group restoration are independent', (t) => {
    const store = new SignatureStore('demo', ':memory:', false, before);
    t.after(() => store.close());
    const members = store.dashboard().accounts;
    const [a, b, pending, missing] = members;
    const assigned = store.change(0, { action: 'assign', target: { group: a.group } });
    deepStrictEqual(
        assigned.accounts.filter((m) => !!m.baselineId).map((m) => m.email),
        [a.email, b.email],
    );
    strictEqual(store.signature(pending.email, 'new'), null);
    strictEqual(store.signature(missing.email, 'new'), null);
    strictEqual(store.signature(email, 'new'), null);
    throws(
        () => store.change(1, { action: 'verify', email: pending.email, version: a.verifiedId! }),
        Problem,
    );
    throws(() => store.change(1, { action: 'assign', target }), Problem);
    throws(() => store.change(1, { action: 'import', email, input }), Problem);
    throws(() => store.change(1, { action: 'assign', target: { email: missing.email } }), Problem);
    throws(() => store.change(0, { action: 'restore', target: { email: a.email } }), /Přehled/);
    store.change(1, { action: 'restore', target: { email: a.email } });
    strictEqual(store.signature(a.email, 'new'), a.versions[0].newPreview);
    strictEqual(store.signature(b.email, 'reply'), b.versions[0].replyPreview + PF_HTML);
    store.change(2, { action: 'restore', target: { group: a.group } });
    strictEqual(store.signature(b.email, 'reply'), b.versions[0].replyPreview);
});

for (const keep of ['current', 'baseline'] as const) {
    void test(
        'manual end retains conflict and both versions until explicit resolution: ' + keep,
        (t) => {
            const store = new SignatureStore('pilot', ':memory:', true, before);
            t.after(() => store.close());
            const first = reviewed(store);
            store.change(first.revision, { action: 'assign', target });
            const later = reviewed(store, { ...input, source: 'edit', newHtml: 'Edited' });
            strictEqual(later.accounts[0].conflict, true);
            strictEqual(store.signature(email, 'new'), input.newHtml + PF_HTML);
            throws(() => store.change(later.revision, { action: 'restore', target }), Problem);
            const ended = store.change(later.revision, { action: 'end' });
            strictEqual(store.signature(email, 'new'), input.newHtml);
            strictEqual(ended.accounts[0].conflict, true);
            const resolved = store.change(ended.revision, { action: 'resolve', email, keep });
            strictEqual(resolved.accounts[0].conflict, false);
            strictEqual(
                store.signature(email, 'new'),
                keep === 'current' ? 'Edited' : input.newHtml,
            );
            deepStrictEqual(resolved.accounts[0].versions, later.accounts[0].versions);
        },
    );
}

void test('group restoration leaves a conflicting member for individual review', (t) => {
    const store = new SignatureStore('demo', ':memory:', false, before);
    t.after(() => store.close());
    const [a, b] = store.dashboard().accounts;
    store.change(0, { action: 'assign', target: { group: a.group } });
    const staged = store.change(1, { action: 'import', email: a.email, input });
    const id = staged.accounts[0].versions.at(-1)!.id;
    store.change(2, { action: 'verify', email: a.email, version: id });
    const result = store.change(3, { action: 'restore', target: { group: a.group } });
    strictEqual(result.accounts[0].conflict, true);
    strictEqual(result.accounts[0].baselineId, a.verifiedId);
    strictEqual(store.signature(b.email, 'new'), b.versions[0].newPreview);
});

void test('no campaign without Exchange clearance, disabled reply never gets a PF alone', (t) => {
    const store = new SignatureStore('pilot', ':memory:', false, before);
    t.after(() => store.close());
    const state = reviewed(store, { ...input, replyHtml: null });
    strictEqual(state.accounts.length, 1);
    strictEqual(state.accounts[0].eligible, false);
    throws(() => store.change(state.revision, { action: 'assign', target }), Problem);
    strictEqual(store.signature(email, 'reply'), null);
    const isolated = new SignatureStore('pilot', ':memory:', true, before);
    t.after(() => isolated.close());
    const ready = reviewed(isolated, { ...input, replyHtml: null });
    isolated.change(ready.revision, { action: 'assign', target });
    strictEqual(isolated.signature(email, 'reply'), null);
});

void test('raw backup is preserved while preview and Office receive only approved safe HTML', (t) => {
    const store = new SignatureStore('pilot', ':memory:', true, before);
    t.after(() => store.close());
    const html =
        '<p style="color:red;background:url(https://example.test/x)" onclick="oops()">Čau</p><script>hidden</script><img src="data:image/png;base64, iVBORw0KGgo="><a href="mailto:test@example.test">Email</a><a href="javascript:bad()">X</a>';
    const pending = store.change(0, {
        action: 'import',
        email,
        input: { ...input, newHtml: html },
    });
    const version = pending.accounts[0].versions[0];
    strictEqual(version.newHtml, html);
    strictEqual(store.signature(email, 'new'), null);
    throws(() => store.change(1, { action: 'assign', target }), Problem);
    store.change(1, { action: 'verify', email, version: version.id });
    const out = store.signature(email, 'new');
    ok(out);
    strictEqual(out, version.newPreview);
    match(out, /Čau/);
    match(out, /mailto:test@example.test/);
    match(out, /data:image\/png;base64,iVBORw0KGgo=/);
    doesNotMatch(out, /onclick|javascript|script|hidden|url\(/i);
    for (const newHtml of [
        PF_HTML,
        '<img src="cid:test">',
        '<img src="image.png">',
        '<img src="data:image/svg+xml;base64,YQ==">',
        '<script>bad()</script>',
        'x'.repeat(30000),
    ]) {
        throws(
            () => store.change(2, { action: 'import', email, input: { ...input, newHtml } }),
            Problem,
        );
    }
    throws(() => inputFrom({ ...input, source: 'demo' }), Problem);
    throws(() => inputFrom({ ...input, newHtml: null, replyHtml: null }), Problem);
    const saved = store.change(2, { action: 'import', email, input });
    strictEqual(saved.accounts[0].eligible, false);
    strictEqual(store.signature(email, 'new'), out);
});
