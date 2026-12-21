import { deepStrictEqual, doesNotMatch, match, ok, strictEqual, throws } from 'node:assert/strict';
import { mkdirSync, mkdtempSync, readdirSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { test, type TestContext } from 'node:test';
import { FORMS_EMAIL, LUCIE_EMAIL, PF_END, PILOT_EMAIL } from '@outlook-signature-manager/shared';
import { readArchive, recordAttempt } from '../src/roaming/archive.js';
import type { CampaignExchange } from '../src/roaming/obo.js';
import type { RoamingData } from '../src/roaming/ows.js';
import { pfCampaign } from '../src/roaming/pfCampaign.js';
import { pfCopy, type switchDefaults } from '../src/roaming/pfWriter.js';
import { groupId } from '../src/signatures/directory.js';

const oid = '11111111-2222-3333-4444-555555555555';
const pilot = '11111111-2222-3333-4444-555555555556';
const forms = '11111111-2222-3333-4444-555555555557';
const launch = { assertion: 'private-assertion', oid, email: LUCIE_EMAIL };
const personal = 'MTZ podpis';
const campaign = 'MTZ podpis PF 2027';
const original: RoamingData = {
    newMessage: personal,
    replyAndForward: personal,
    signatures: [personal, 'Other', 'Third'].map((name) => ({
        name,
        html: '<b>Test signature</b>',
        text: 'Test signature',
    })),
};
const copy = pfCopy(original);
const active = { ...copy, newMessage: campaign, replyAndForward: campaign };
const end = Date.parse(PF_END);

function setup(t: TestContext, withOriginal = true) {
    const root = mkdtempSync(join(tmpdir(), 'roaming-campaign-'));
    t.after(() => rmSync(root, { recursive: true, force: true }));
    const directory = join(root, 'archive');
    const roster = join(root, 'roster');
    mkdirSync(directory);
    mkdirSync(roster);
    const env = {
        ROAMING_LUCIE_OID: oid,
        ROAMING_LUCIE_CAMPAIGN: 'true',
        ROAMING_LUCIE_EXCHANGE_AFTER: '2026-12-17T09:00:00Z',
    };
    let time = Date.parse('2026-12-17T10:00:00Z');
    const iso = () => new Date(time).toISOString();
    function at(instant: number, include = true) {
        time = instant;
        const members = [
            { oid: pilot, email: PILOT_EMAIL, name: 'Pilot', inGroup: true },
            { oid: forms, email: FORMS_EMAIL, name: 'Forms', inGroup: false },
            ...(include ? [{ oid, email: LUCIE_EMAIL, name: 'Lucie', inGroup: true }] : []),
        ];
        writeFileSync(
            join(roster, 'roster.json'),
            JSON.stringify({ groupId, syncedAt: iso(), memberCount: members.length - 1, members }),
        );
    }
    at(time);
    const owner = { directory, oid, email: LUCIE_EMAIL };
    const archive = (data: RoamingData) =>
        recordAttempt(owner, iso(), iso(), { state: 'ok', data });
    const snapshot = () => readArchive(owner).snapshot!;
    if (withOriginal) archive(original);
    archive(copy);
    const hash = snapshot().digest;
    const mail = { current: structuredClone(copy), active: true };
    const restart = () =>
        pfCampaign(
            directory,
            roster,
            () => mail.active,
            env,
            () => time,
        )!;
    const worker = restart();
    const writes: boolean[] = [];
    const grants: string[] = [];
    // OBO tests cover cryptography. This fake checks binding and disposal across worker restarts.
    const envelopes = new Map<string, { context: string; token: string }>();
    const exchange: CampaignExchange = {
        start(assertion) {
            grants.push('start');
            strictEqual(assertion, launch.assertion);
            return Promise.resolve({ access: 'private-access', refresh: 'private-refresh' });
        },
        renew(refresh) {
            grants.push('renew');
            match(refresh, /^private-refresh/);
            return Promise.resolve({ access: 'private-access-new', refresh: refresh + '-new' });
        },
        seal(token, context) {
            const key = 'sealed-test-' + envelopes.size;
            envelopes.set(key, { token, context });
            return key;
        },
        unseal(key, context) {
            const item = envelopes.get(key);
            ok(item);
            strictEqual(item.context, context);
            return item.token;
        },
    };
    const change: typeof switchDefaults = (token, expected, activate, _request, beforePatch) => {
        match(token, /^private-access/);
        deepStrictEqual(expected, mail.current);
        beforePatch?.();
        writes.push(activate);
        const value = activate ? campaign : personal;
        mail.current = { ...expected, newMessage: value, replyAndForward: value };
        return Promise.resolve(structuredClone(mail.current));
    };
    const services = {
        exchange: () => exchange,
        read: () => Promise.resolve(structuredClone(mail.current)),
        switch: change,
    };
    function disk() {
        return [directory, roster]
            .flatMap((dir) => readdirSync(dir).map((file) => readFileSync(join(dir, file), 'utf8')))
            .join('\n');
    }
    async function activate() {
        worker.start(hash);
        await worker.run(services, launch);
        strictEqual(worker.status()?.state, 'active');
        strictEqual(worker.status()?.baseline, hash);
        deepStrictEqual(mail.current, active);
        strictEqual(snapshot().newMessage, campaign);
        strictEqual(snapshot().replyAndForward, campaign);
        deepStrictEqual(writes, [true]);
    }
    return {
        worker,
        restart,
        env,
        hash,
        services,
        exchange,
        mail,
        archive,
        snapshot,
        at,
        disk,
        activate,
        writes,
        grants,
    };
}

void test('the saved copy needs an explicit start, the pinned Office identity and current membership', async (t) => {
    const { worker, hash, services, grants, writes, at } = setup(t);
    strictEqual(worker.status()?.state, 'ready');
    await worker.run(services, launch);
    throws(() => worker.start('a'.repeat(64)));
    worker.start(hash);
    throws(() => worker.start(hash));
    strictEqual(worker.status()?.state, 'queued');
    await worker.run(services);
    await worker.run(services, { ...launch, oid: pilot });
    await worker.run(services, { ...launch, email: PILOT_EMAIL });
    at(Date.parse('2026-12-17T10:01:00Z'), false);
    await worker.run(services, launch);
    deepStrictEqual(grants, []);
    deepStrictEqual(writes, []);
});

void test('a cancelled request cannot activate on a later launch or restart', async (t) => {
    const { worker, services, hash, restart, grants, writes } = setup(t);
    worker.start(hash);
    throws(() => worker.restore('a'.repeat(64)));
    worker.restore(hash);
    await worker.run(services);
    strictEqual(worker.status()?.state, 'cancelled');
    await restart().run(services, launch);
    deepStrictEqual(grants, []);
    deepStrictEqual(writes, []);
});

void test('cancellation during the final Outlook check prevents PATCH and allows a new explicit request', async (t) => {
    const { worker, services, mail, hash, writes, disk } = setup(t);
    worker.start(hash);
    const change = services.switch;
    services.switch = (token, current, on, request, beforePatch) => {
        worker.restore(hash);
        return change(token, current, on, request, beforePatch);
    };
    await worker.run(services, launch);
    strictEqual(worker.status()?.state, 'cancelled');
    strictEqual(worker.status()?.canRestart, true);
    deepStrictEqual(mail.current, copy);
    deepStrictEqual(writes, []);
    doesNotMatch(disk(), /sealed-test-/);
    services.switch = change;
    worker.start(hash);
    await worker.run(services, launch);
    deepStrictEqual(writes, [true]);
});

void test('the exception for a combined read grant is bound to the pinned membership and cutoff', (t) => {
    const { worker, at } = setup(t);
    strictEqual(worker.authorizedReader(oid), true);
    strictEqual(worker.authorizedReader(pilot), false);
    at(end, false);
    strictEqual(worker.authorizedReader(oid), false);
    at(end + 86400000);
    strictEqual(worker.authorizedReader(oid), false);
});

void test('missing Exchange clearance blocks queuing and a future clearance delays activation', async (t) => {
    const { restart, env, hash, at, grants, services, writes } = setup(t);
    env.ROAMING_LUCIE_EXCHANGE_AFTER = '';
    const blocked = restart();
    strictEqual(blocked.status()?.reason, 'exchange');
    throws(() => blocked.start(hash));
    const after = '2026-12-17T11:00:00.000Z';
    env.ROAMING_LUCIE_EXCHANGE_AFTER = after;
    const delayed = restart();
    delayed.start(hash);
    strictEqual(delayed.status()?.exchangeAfter, after);
    at(Date.parse(after) - 1);
    await delayed.run(services, launch);
    deepStrictEqual(grants, []);
    deepStrictEqual(writes, []);
    at(Date.parse(after));
    await delayed.run(services, launch);
    deepStrictEqual(writes, [true]);
});

void test('an expired or stale request never starts the campaign', async (t) => {
    const { worker, hash, at, archive, services, grants } = setup(t);
    archive({ ...copy, replyAndForward: 'Other' });
    throws(() => worker.start(hash));
    archive(copy);
    worker.start(hash);
    at(end);
    await worker.run(services, launch);
    strictEqual(worker.status()?.state, 'cancelled');
    throws(() => worker.start(hash));
    deepStrictEqual(grants, []);
});

void test('changed archive or live defaults while queued prevent both writes', async (t) => {
    for (const where of ['archive', 'outlook']) {
        const { worker, services, mail, hash, archive, writes } = setup(t);
        worker.start(hash);
        const changed = { ...copy, newMessage: 'Third' };
        if (where === 'archive') archive(changed);
        else mail.current = changed;
        await worker.run(services, launch);
        strictEqual(worker.status()?.state, 'conflict');
        deepStrictEqual(writes, []);
    }
});

void test('the named PF copy must match the immutable archived original and campaign content', async (t) => {
    for (const problem of ['missing original', 'changed original', 'changed copy']) {
        const { worker, services, mail, snapshot, archive, writes } = setup(
            t,
            problem !== 'missing original',
        );
        if (problem === 'changed original') mail.current.signatures[1].html = '<i>Changed</i>';
        if (problem === 'changed copy') mail.current.signatures[3].html += '<b>Unexpected</b>';
        archive(mail.current);
        const digest = snapshot().digest;
        worker.start(digest);
        await worker.run(services, launch);
        strictEqual(worker.status()?.state, 'conflict', problem);
        deepStrictEqual(writes, []);
    }
});

void test('missing renewable delegation fails closed without leaking provider details', async (t) => {
    for (const step of ['start', 'renew'] as const) {
        const { worker, services, hash, exchange, writes, disk } = setup(t);
        exchange[step] = () => Promise.reject(new Error('private-refresh missing'));
        worker.start(hash);
        await worker.run(services, launch);
        strictEqual(worker.status()?.state, 'queued');
        strictEqual(worker.status()?.reason, 'auth');
        deepStrictEqual(writes, []);
        doesNotMatch(disk() + JSON.stringify(worker.status()), /sealed-test-|private-/);
    }
});

void test('server restores both defaults without Outlook across restart at Prague midnight, manual end or early restore', async (t) => {
    for (const reason of ['expiry', 'end', 'restore']) {
        const { activate, restart, grants, hash, mail, services, disk, snapshot, writes, at } =
            setup(t);
        await activate();
        const resumed = restart();
        strictEqual(resumed.status()?.endsAt, PF_END);
        match(disk(), /sealed-test-/);
        doesNotMatch(disk(), /private-/);
        doesNotMatch(JSON.stringify(resumed.status()), /sealed-test-|private-/);
        if (reason === 'expiry') {
            at(end - 1);
            await resumed.run(services);
            strictEqual(resumed.status()?.state, 'active');
            deepStrictEqual(writes, [true]);
            at(end);
        } else if (reason === 'end') mail.active = false;
        else resumed.restore(hash);
        await resumed.run(services);
        strictEqual(resumed.status()?.state, 'restored');
        deepStrictEqual(mail.current, copy);
        strictEqual(snapshot().digest, hash);
        deepStrictEqual(grants, ['start', 'renew', 'renew']);
        doesNotMatch(disk(), /sealed-test-|private-/);
        await restart().run(services, launch);
        deepStrictEqual(writes, [true, false]);
    }
});

void test('a partial activation with a lost response restores automatically after worker restart', async (t) => {
    const { worker, hash, services, mail, restart, writes, disk } = setup(t);
    const change = services.switch;
    services.switch = (token, expected, on, request, beforePatch) => {
        if (!on) return change(token, expected, on, request, beforePatch);
        beforePatch?.();
        writes.push(on);
        mail.current = { ...expected, newMessage: campaign };
        return Promise.reject(new Error('private-access interrupted'));
    };
    worker.start(hash);
    await worker.run(services, launch);
    strictEqual(worker.status()?.state, 'restoring');
    strictEqual(mail.current.newMessage, campaign);
    strictEqual(mail.current.replyAndForward, personal);
    await restart().run(services);
    deepStrictEqual(mail.current, copy);
    deepStrictEqual(writes, [true, false]);
    strictEqual(worker.status()?.state, 'restored');
    doesNotMatch(disk(), /sealed-test-|private-/);
});

void test('revocation at expiry allows one fresh launch to recover or drops the token at cutoff', async (t) => {
    for (const recover of [false, true]) {
        const { worker, activate, at, services, exchange, writes, disk } = setup(t);
        await activate();
        exchange.renew = () => Promise.reject(new Error('private-refresh expired'));
        at(end);
        await worker.run(services);
        strictEqual(worker.status()?.state, 'restoring');
        strictEqual(worker.status()?.reason, 'auth');
        if (recover) await worker.run(services, launch);
        else {
            at(end + 24 * 60 * 60_000);
            await worker.run(services);
        }
        strictEqual(worker.status()?.state, recover ? 'restored' : 'error');
        deepStrictEqual(writes, recover ? [true, false] : [true]);
        doesNotMatch(disk(), /sealed-test-|private-/);
    }
});

void test('simultaneous signature or default edits are preserved as conflicts at expiry', async (t) => {
    for (const field of ['signature', 'default']) {
        const { activate, mail, services, at, worker, writes } = setup(t);
        await activate();
        const changed = structuredClone(active);
        if (field === 'signature') changed.signatures[0].html = '<b>Edited</b>';
        else changed.replyAndForward = 'Other';
        mail.current = structuredClone(changed);
        at(end);
        await worker.run(services);
        strictEqual(worker.status()?.state, 'conflict');
        deepStrictEqual(mail.current, changed);
        deepStrictEqual(writes, [true]);
    }
});
