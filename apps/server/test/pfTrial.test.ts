import { deepStrictEqual, doesNotMatch, strictEqual, throws } from 'node:assert/strict';
import { mkdirSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { test, type TestContext } from 'node:test';
import { FORMS_EMAIL, LUCIE_EMAIL, PILOT_EMAIL } from '@outlook-signature-manager/shared';
import { readArchive, recordAttempt } from '../src/roaming/archive.js';
import type { RoamingData } from '../src/roaming/ows.js';
import { pfTrial, type TrialServices } from '../src/roaming/pfTrial.js';
import { pfCopy, PfWriteError } from '../src/roaming/pfWriter.js';
import { groupId } from '../src/signatures/directory.js';

const oid = '11111111-2222-3333-4444-555555555555';
const pilot = '11111111-2222-3333-4444-555555555556';
const forms = '11111111-2222-3333-4444-555555555557';
const personal = 'MTZ podpis';
const campaign = 'MTZ podpis PF 2027';
const original: RoamingData = {
    newMessage: personal,
    replyAndForward: personal,
    signatures: [personal, 'One', 'Two'].map((name) => ({
        name,
        html: '<b>example signature</b>',
        text: 'example signature',
    })),
};
const copy = pfCopy(original);
const active = { ...copy, newMessage: campaign, replyAndForward: campaign };
const start = Date.parse('2026-12-17T10:00:00Z');

function setup(t: TestContext) {
    const root = mkdtempSync(join(tmpdir(), 'pf-trial-'));
    t.after(() => rmSync(root, { recursive: true, force: true }));
    const directory = join(root, 'archive');
    const roster = join(root, 'roster');
    mkdirSync(directory);
    mkdirSync(roster);
    const owner = { directory, oid, email: LUCIE_EMAIL };
    let time = start;
    const clock = () => time;
    const advance = (ms: number) => {
        time += ms;
    };
    const iso = () => new Date(time).toISOString();
    const until = start + 30 * 60_000;
    const env = { ROAMING_LUCIE_OID: oid, ROAMING_PF_TRIAL_UNTIL: new Date(until).toISOString() };
    function members(include: boolean) {
        writeFileSync(
            join(roster, 'roster.json'),
            JSON.stringify({
                groupId,
                syncedAt: iso(),
                memberCount: include ? 2 : 1,
                members: [
                    { oid: pilot, email: PILOT_EMAIL, name: 'Pilot', inGroup: true },
                    { oid: forms, email: FORMS_EMAIL, name: 'Forms', inGroup: false },
                    ...(include ? [{ oid, email: LUCIE_EMAIL, name: 'Trial', inGroup: true }] : []),
                ],
            }),
        );
    }
    members(true);
    const archive = (data: RoamingData) =>
        recordAttempt(owner, iso(), iso(), { state: 'ok', data });
    const snapshot = () => readArchive(owner).snapshot!;
    archive(original);
    const hash = snapshot().digest;
    const instance = () => pfTrial(directory, roster, env, clock)!;
    const trial = instance();
    const calls: string[] = [];
    const mail = { current: structuredClone(original), campaign: true };
    const services: TrialServices = {
        campaignActive: () => mail.campaign,
        exchange: (assertion) => {
            calls.push('exchange');
            strictEqual(assertion, 'test-assertion');
            return Promise.resolve('test-token');
        },
        read: (token) => {
            calls.push('read');
            strictEqual(token, 'test-token');
            return Promise.resolve(structuredClone(mail.current));
        },
        copy: (token, data) => {
            calls.push('copy');
            strictEqual(token, 'test-token');
            deepStrictEqual(data, original);
            mail.current = structuredClone(copy);
            return Promise.resolve(structuredClone(copy));
        },
        switch: (token, data, activate) => {
            calls.push(activate ? 'activate' : 'restore');
            strictEqual(token, 'test-token');
            deepStrictEqual(data, mail.current);
            mail.current = structuredClone(activate ? active : copy);
            return Promise.resolve(structuredClone(mail.current));
        },
        sleep: (ms) => {
            advance(ms);
            return Promise.resolve();
        },
    };
    const run = () => instance().run('test-assertion', oid, LUCIE_EMAIL, services);
    const receipt = () => readFileSync(join(directory, 'pf-result-' + until + '.json'), 'utf8');
    return {
        trial,
        hash,
        services,
        run,
        calls,
        mail,
        snapshot,
        clock,
        advance,
        archive,
        members,
        receipt,
    };
}

void test('only an explicitly queued request for the pinned group identity runs, once across restarts', async (t) => {
    const { trial, hash, services, run, calls, mail, snapshot, clock, advance, members, receipt } =
        setup(t);
    strictEqual(await run(), false);
    strictEqual(trial.status()?.state, 'ready');
    throws(() => trial.queue('a'.repeat(64)));
    trial.queue(hash);
    throws(() => trial.queue(hash));
    strictEqual(trial.status()?.state, 'queued');
    strictEqual(await trial.run('test-assertion', pilot, LUCIE_EMAIL, services), false);
    strictEqual(await trial.run('test-assertion', oid, PILOT_EMAIL, services), false);
    members(false);
    strictEqual(await run(), false);
    strictEqual(trial.status(), undefined);
    members(true);
    deepStrictEqual(calls, []);
    let first = true;
    services.sleep = (ms) => {
        if (first) {
            first = false;
            deepStrictEqual(trial.status(), {
                state: 'active',
                restoreAt: new Date(start + 180000).toISOString(),
            });
            strictEqual(snapshot().newMessage, campaign);
            strictEqual(snapshot().replyAndForward, campaign);
            deepStrictEqual(mail.current, active);
        }
        advance(ms);
        return Promise.resolve();
    };
    const running = run();
    strictEqual(trial.status()?.state, 'running');
    strictEqual(await run(), false);
    strictEqual(await running, true);
    strictEqual(clock(), start + 180000);
    deepStrictEqual(mail.current, copy);
    strictEqual(snapshot().newMessage, personal);
    strictEqual(snapshot().replyAndForward, personal);
    strictEqual(snapshot().signatures.length, 4);
    deepStrictEqual(trial.status(), { state: 'restored' });
    strictEqual(await run(), false);
    throws(() => trial.queue(hash));
    deepStrictEqual(calls, ['exchange', 'read', 'copy', 'activate', 'read', 'restore']);
    doesNotMatch(receipt(), /test-token|test-assertion|example signature/);
});

void test('a stale archive or cloud change prevents even a copy, with no retry on the next launch', async (t) => {
    for (const where of ['archive', 'cloud', 'during-exchange']) {
        const { trial, hash, services, run, calls, mail, archive } = setup(t);
        trial.queue(hash);
        const changed = structuredClone(original);
        changed.signatures[2].text = 'edited';
        if (where === 'archive') archive(changed);
        else if (where === 'cloud') mail.current = changed;
        else
            services.exchange = () => {
                calls.push('exchange');
                archive(changed);
                return Promise.resolve('test-token');
            };
        await run();
        strictEqual(trial.status()?.state, 'conflict');
        strictEqual(await run(), false);
        deepStrictEqual(
            calls,
            where === 'archive' ? [] : where === 'cloud' ? ['exchange', 'read'] : ['exchange'],
        );
    }
});

void test('an existing fourth signature requires a matching, immutable three-signature baseline', async (t) => {
    for (const edited of [true, false]) {
        const { trial, archive, mail, services, snapshot, run, calls } = setup(t);
        mail.current = structuredClone(copy);
        if (edited) mail.current.signatures[1].html = '<b>different</b>';
        archive(mail.current);
        trial.queue(snapshot().digest);
        services.copy = (_token, current) => {
            calls.push('reuse');
            return Promise.resolve(current);
        };
        await run();
        strictEqual(calls.includes('reuse'), !edited);
        strictEqual(calls.includes('activate'), !edited);
        strictEqual(trial.status()?.state, edited ? 'conflict' : 'restored');
    }
});

void test('expired requests and stopped campaigns never request a delegated token', async (t) => {
    for (const expired of [true, false]) {
        const { trial, hash, run, mail, advance, calls } = setup(t);
        trial.queue(hash);
        if (expired) advance(600000);
        else mail.campaign = false;
        await run();
        deepStrictEqual(calls, []);
        strictEqual(trial.status()?.state, 'error');
        strictEqual(await run(), false);
    }
});

void test('partial activation or lost acknowledgment triggers immediate verified restore, without a second activation', async (t) => {
    const { trial, hash, services, run, calls, mail, clock, receipt, snapshot } = setup(t);
    trial.queue(hash);
    const change = services.switch!;
    services.switch = (token, data, activate) => {
        if (!activate) return change(token, data, false);
        calls.push('activate');
        mail.current = { ...copy, newMessage: campaign };
        return Promise.reject(new Error('test-token example signature'));
    };
    await run();
    strictEqual(trial.status()?.state, 'error');
    doesNotMatch(receipt(), /test-token|test-assertion|example signature/);
    strictEqual(clock(), start);
    strictEqual(await run(), false);
    deepStrictEqual(calls, ['exchange', 'read', 'copy', 'activate', 'read', 'restore']);
    deepStrictEqual(mail.current, copy);
    strictEqual(snapshot().newMessage, personal);
    strictEqual(snapshot().signatures.length, 4);
});

void test('manual end restores early and retries only a transient restoration failure', async (t) => {
    const { trial, hash, services, run, calls, mail, clock, advance } = setup(t);
    trial.queue(hash);
    services.sleep = (ms) => {
        advance(ms);
        mail.campaign = false;
        return Promise.resolve();
    };
    const change = services.switch!;
    let first = true;
    services.switch = (token, data, activate) => {
        if (!activate && first) {
            first = false;
            calls.push('restore-failed');
            return Promise.reject(new PfWriteError('restore-network'));
        }
        return change(token, data, activate);
    };
    await run();
    strictEqual(clock(), start + 7000);
    strictEqual(trial.status()?.state, 'restored');
    deepStrictEqual(mail.current, copy);
    deepStrictEqual(calls, [
        'exchange',
        'read',
        'copy',
        'activate',
        'read',
        'restore-failed',
        'read',
        'restore',
    ]);
});

void test('concurrent edits during the active window are retained as a conflict, with no forced restore', async (t) => {
    for (const field of ['signature', 'default']) {
        const { trial, hash, services, run, calls, mail, advance } = setup(t);
        trial.queue(hash);
        const changed = structuredClone(active);
        if (field === 'signature') changed.signatures[0].html = '<b>modified</b>';
        else changed.replyAndForward = 'Two';
        services.sleep = (ms) => {
            advance(ms);
            mail.current = changed;
            return Promise.resolve();
        };
        await run();
        strictEqual(trial.status()?.state, 'conflict');
        strictEqual(await run(), false);
        deepStrictEqual(mail.current, changed);
        deepStrictEqual(calls, ['exchange', 'read', 'copy', 'activate', 'read']);
    }
});
