import { deepStrictEqual, doesNotMatch, match, ok, strictEqual, throws } from 'node:assert/strict';
import { mkdtempSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { DatabaseSync } from 'node:sqlite';
import { test } from 'node:test';
import {
    FORMS_EMAIL,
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

const formsTarget = { email: FORMS_EMAIL };

void test('only a writable pilot can provision the single, locked, verified empty original', (t) => {
    const demo = new SignatureStore('demo', ':memory:', false, before, false, true);
    const store = new SignatureStore('pilot', ':memory:', true, before);
    t.after(() => {
        demo.close();
        store.close();
    });
    throws(() => demo.registerEmptyForms(), { status: 403 });
    strictEqual(demo.signature(FORMS_EMAIL, 'new'), null);
    const prior = reviewed(store);
    store.registerEmptyForms();
    const state = store.dashboard();
    strictEqual(state.revision, prior.revision + 1);
    strictEqual(state.accounts.length, 2);
    deepStrictEqual(state.accounts[0], prior.accounts[0]);
    const forms = state.accounts[1];
    strictEqual(forms.email, FORMS_EMAIL);
    strictEqual(forms.name, 'Formuláře HAGEMANN');
    strictEqual(forms.group, 'Web');
    strictEqual(forms.status, 'verified');
    strictEqual(forms.eligible, false);
    strictEqual(forms.baselineId, null);
    strictEqual(forms.versions.length, 1);
    const [backup] = forms.versions;
    strictEqual(forms.verifiedId, backup.id);
    strictEqual(backup.source, 'new-outlook');
    strictEqual(backup.name, 'Bez podpisu');
    strictEqual(backup.createdAt, before().toISOString());
    strictEqual(backup.verifiedAt, backup.createdAt);
    strictEqual(backup.newHtml, null);
    strictEqual(backup.replyHtml, null);
    strictEqual(backup.newPreview, null);
    strictEqual(backup.replyPreview, null);
    throws(() => store.change(state.revision, { action: 'assign', target: formsTarget }), {
        status: 409,
    });
    for (const source of ['web', 'edit'] as const) {
        throws(
            () =>
                store.change(state.revision, {
                    action: 'import',
                    email: FORMS_EMAIL,
                    input: { ...input, source },
                }),
            { status: 403 },
        );
    }
    throws(
        () =>
            store.change(state.revision, {
                action: 'verify',
                email: FORMS_EMAIL,
                version: backup.id,
            }),
        { status: 403 },
    );
    store.registerEmptyForms();
    deepStrictEqual(store.dashboard(), state);
});

void test('forms-only clearance serves PF in both modes until restoration or expiry', (t) => {
    let now = before();
    const store = new SignatureStore('pilot', ':memory:', false, () => now, false, true);
    t.after(() => store.close());
    const pilot = reviewed(store);
    strictEqual(pilot.accounts[0].eligible, false);
    strictEqual(store.signature(FORMS_EMAIL, 'new'), null);
    store.registerEmptyForms();
    const state = store.dashboard();
    strictEqual(state.accounts[1].eligible, true);
    throws(() => store.change(state.revision, { action: 'assign', target }), { status: 409 });
    const expectForms = (expected: string | null) => {
        strictEqual(store.signature(FORMS_EMAIL, 'new'), expected);
        strictEqual(store.signature(FORMS_EMAIL, 'reply'), expected);
        strictEqual(store.signature(email, 'new'), input.newHtml);
        strictEqual(store.signature(email, 'reply'), input.replyHtml);
    };
    expectForms(null);
    for (const restore of [formsTarget, { group: 'Web' }]) {
        const assigned = store.change(store.dashboard().revision, {
            action: 'assign',
            target: formsTarget,
        });
        strictEqual(assigned.accounts[1].baselineId, state.accounts[1].verifiedId);
        store.registerEmptyForms();
        deepStrictEqual(store.dashboard(), assigned);
        expectForms(PF_HTML);
        store.change(assigned.revision, { action: 'restore', target: restore });
        expectForms(null);
    }
    store.change(store.dashboard().revision, { action: 'assign', target: formsTarget });
    now = new Date(PF_END);
    expectForms(null);
    const ended = store.dashboard();
    strictEqual(ended.campaign.endedAt, PF_END);
    strictEqual(ended.accounts[1].baselineId, null);
    deepStrictEqual(ended.accounts[1].versions, state.accounts[1].versions);
    now = before();
    expectForms(null);
    throws(() => store.change(ended.revision, { action: 'assign', target: formsTarget }), {
        status: 409,
    });
});

void test('read-only pilot gates active signatures independently and honors expiration and manual end', (t) => {
    const temp = mkdtempSync(join(tmpdir(), 'signatures-forms-'));
    const path = join(temp, 'test.sqlite');
    const store = new SignatureStore('pilot', path, true, before, false, true);
    let now = before();
    const pilot = new SignatureStore('pilot', path, true, before, true);
    const forms = new SignatureStore('pilot', path, false, () => now, true, true);
    t.after(() => {
        forms.close();
        pilot.close();
        store.close();
        rmSync(temp, { recursive: true, force: true });
    });
    throws(() => forms.registerEmptyForms(), { status: 403 });
    store.registerEmptyForms();
    const ready = reviewed(store);
    const assigned = store.change(ready.revision, { action: 'assign', target });
    const both = store.change(assigned.revision, { action: 'assign', target: formsTarget });
    strictEqual(pilot.signature(email, 'new'), input.newHtml + PF_HTML);
    strictEqual(pilot.signature(FORMS_EMAIL, 'new'), null);
    strictEqual(forms.signature(email, 'new'), input.newHtml);
    strictEqual(forms.signature(FORMS_EMAIL, 'new'), PF_HTML);
    now = new Date(PF_END);
    strictEqual(forms.signature(FORMS_EMAIL, 'reply'), null);
    deepStrictEqual(store.dashboard(), both);
    now = before();
    store.change(both.revision, { action: 'end' });
    strictEqual(forms.signature(FORMS_EMAIL, 'reply'), null);
    strictEqual(pilot.signature(email, 'new'), input.newHtml);
});

void test('failed registration rolls back and modified or unreviewed originals are never reapproved', (t) => {
    const temp = mkdtempSync(join(tmpdir(), 'signatures-forms-'));
    const path = join(temp, 'test.sqlite');
    const store = new SignatureStore('pilot', path, false, before, false, true);
    const db = new DatabaseSync(path);
    t.after(() => {
        db.close();
        store.close();
        rmSync(temp, { recursive: true, force: true });
    });
    const initial = store.dashboard();
    db.exec(
        "CREATE TRIGGER reject_review BEFORE INSERT ON reviews BEGIN SELECT RAISE(ABORT,'Test failure'); END",
    );
    throws(() => store.registerEmptyForms(), /Test failure/);
    deepStrictEqual(store.dashboard(), initial);
    db.exec('DROP TRIGGER reject_review');
    db.prepare("INSERT INTO accounts VALUES (?, 'Other', 'Web', NULL, NULL)").run(
        FORMS_EMAIL.toUpperCase(),
    );
    throws(() => store.registerEmptyForms(), { status: 409 });
    db.prepare('DELETE FROM accounts WHERE email=?').run(FORMS_EMAIL.toUpperCase());
    deepStrictEqual(store.dashboard(), initial);
    store.registerEmptyForms();
    const assigned = store.change(1, { action: 'assign', target: formsTarget });
    const id = assigned.accounts[1].verifiedId!;
    throws(
        () => db.prepare("UPDATE versions SET original='changed' WHERE id=?").run(id),
        /Immutable/,
    );
    throws(() => db.prepare('DELETE FROM versions WHERE id=?').run(id), /Immutable/);
    const reject = () => {
        throws(() => store.registerEmptyForms(), { status: 409 });
        strictEqual(store.dashboard().revision, assigned.revision);
        strictEqual(store.signature(FORMS_EMAIL, 'new'), null);
        strictEqual(store.signature(FORMS_EMAIL, 'reply'), null);
    };
    db.prepare("UPDATE accounts SET team='Other' WHERE email=?").run(FORMS_EMAIL);
    reject();
    db.prepare("UPDATE accounts SET team='Web', baselineId='conflict' WHERE email=?").run(
        FORMS_EMAIL,
    );
    reject();
    db.prepare('UPDATE accounts SET baselineId=verifiedId WHERE email=?').run(FORMS_EMAIL);
    db.prepare('DELETE FROM reviews WHERE id=?').run(id);
    reject();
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
