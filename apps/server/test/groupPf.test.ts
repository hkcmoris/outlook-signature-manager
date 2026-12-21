import { deepStrictEqual, ok, strictEqual, throws } from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { tmpdir } from 'node:os';
import { test, type TestContext } from 'node:test';
import {
    PILOT_EMAIL,
    LUCIE_EMAIL,
    FORMS_EMAIL,
    PF_SK_URL,
    PF_URL,
    type GroupPfOperation,
} from '@outlook-signature-manager/shared';
import { groupId } from '../src/signatures/directory.js';
import { recordAttempt } from '../src/roaming/archive.js';
import { end, ownsPilot, readControl, readReceipt, saveReceipt } from '../src/roaming/groupJobs.js';
import { groupPfAdmin } from '../src/roaming/groupPf.js';
import { groupWorker } from '../src/roaming/groupWorker.js';
import { groupPlan } from '../src/roaming/groupWriter.js';
import { logoPlan } from '../src/roaming/logoInstall.js';
import { groupSync } from '../src/roaming/sync.js';
import { fixture, original, two } from './groupMailbox.js';

const employee = 'staff@hagemann.cz';
const slovak = 'michal.casnocha@hagemann.sk';
const ids = new Map(
    [PILOT_EMAIL, FORMS_EMAIL, LUCIE_EMAIL, employee, slovak].map((email, i) => [
        email,
        'aaaaaaaa-aaaa-aaaa-aaaa-00000000000' + i,
    ]),
);
function setup(t: TestContext) {
    let now = end - 7 * 86400_000;
    const clock = () => now;
    const directory = mkdtempSync(join(tmpdir(), 'pf-group-'));
    t.after(() => rmSync(directory, { recursive: true, force: true }));
    const boxes = new Map(
        [...ids.keys()].map((email) => [
            email,
            fixture(email === employee ? two : original, true, email),
        ]),
    );
    function roster(excluded = '', reassign = '') {
        const members = [...ids]
            .filter(([email]) => email !== excluded)
            .map(([email, oid]) => ({
                email,
                oid: email === reassign ? 'bbbbbbbb-1111-2222-3333-444444444444' : oid,
                name: email,
                inGroup: email !== FORMS_EMAIL,
            }));
        writeFileSync(
            join(directory, 'roster.json'),
            JSON.stringify({
                syncedAt: new Date(now).toISOString(),
                groupId,
                memberCount: members.length - 1,
                members,
            }),
        );
    }
    roster();
    function capture(email: string) {
        const stamp = new Date(now).toISOString();
        recordAttempt({ email, directory, oid: ids.get(email)! }, stamp, stamp, {
            state: 'ok',
            data: boxes.get(email)!.data,
        });
    }
    for (const email of ids.keys()) capture(email);
    const settings = {
        directory,
        roster: directory,
        clock,
        active: () => true,
        pilotOid: ids.get(PILOT_EMAIL)!,
        slovakOid: ids.get(slovak)!,
    };
    const admin = groupPfAdmin(settings);
    function row(email = employee) {
        return admin.dashboard().rows.find((r) => r.email === email)!;
    }
    function act(operation: GroupPfOperation, ...emails: string[]) {
        admin.command({
            action: 'group-pf',
            revision: admin.dashboard().revision,
            operation,
            targets: emails.map((email) => ({ email, digest: row(email).digest })),
        });
    }
    const ex: string[] = [];
    const status = { ready: false, auth: true, canUnseal: true };
    const worker = () =>
        groupWorker(settings, {
            exception: ({ email, action }) => {
                ex.push(email + '/' + action);
                return status.ready ? 'ready' : 'waiting';
            },
            exchange: () => ({
                start: (assertion) =>
                    Promise.resolve({ refresh: 'secret-' + assertion, access: 'temporary' }),
                renew: (refresh) =>
                    status.auth
                        ? Promise.resolve({ access: 'mock', refresh })
                        : Promise.reject(new Error('private tenant message')),
                seal: (refresh, context) => {
                    strictEqual(refresh, 'secret-sso');
                    return 'encrypted-' + context;
                },
                unseal: (envelope, context) => {
                    if (!status.canUnseal) throw new Error('test key unavailable');
                    strictEqual(envelope, 'encrypted-' + context);
                    return 'secret-sso';
                },
            }),
            request: (url, init) => {
                ok(typeof url === 'string');
                const email = new URL(url).pathname.split('/')[2];
                return boxes.get(email)!.request(url, init);
            },
        });
    const run = worker();
    const launch = (email = employee, oid = ids.get(email)!) =>
        run.run({ email, oid, assertion: 'sso' });
    const approve = (...emails: string[]) => {
        act('verify', ...emails);
        act('approve', ...emails);
    };
    return {
        boxes,
        row,
        act,
        launch,
        admin,
        settings,
        approve,
        worker,
        capture,
        ex,
        status,
        roster,
        advance: (ms: number) => (now += ms),
        expire: () => (now = end),
    };
}

void test('fresh live data invalidates a reviewed preview before the first copy and can be reviewed again', async (t) => {
    const f = setup(t);
    f.act('start-group');
    f.approve(employee);
    const old = f.row().digest!;
    const mailbox = f.boxes.get(employee)!;
    mailbox.data.signatures[0].html = '<div>New version</div>';
    await f.launch();
    strictEqual(mailbox.writes.length, 0);
    strictEqual(f.row().state, 'review');
    strictEqual(f.row().verified, false);
    strictEqual(f.admin.preview(old), undefined);
    ok(f.admin.preview(f.row().digest!)?.original.signatures[0].preview.includes('New version'));
    f.act('verify', employee);
    f.status.ready = true;
    await f.worker().run();
    strictEqual(f.row().state, 'active');
    strictEqual(mailbox.writes.length, 3);
});

void test('a broken key prevents even the first copy, and a later read failure cannot trigger reactivation over a manual edit', async (t) => {
    const f = setup(t);
    f.approve(employee);
    f.act('start', employee);
    const mailbox = f.boxes.get(employee)!;
    f.status.ready = true;
    f.status.canUnseal = false;
    await f.launch();
    strictEqual(mailbox.writes.length, 0);
    strictEqual(f.ex.length, 0);
    strictEqual(f.row().connected, false);
    f.status.canUnseal = true;
    await f.launch();
    strictEqual(f.row().state, 'active');
    f.advance(901_000);
    f.status.auth = false;
    await f.launch();
    strictEqual(f.row().state, 'error');
    mailbox.data.newMessage = two.newMessage;
    mailbox.data.replyAndForward = two.replyAndForward;
    f.status.auth = true;
    await f.launch();
    strictEqual(f.row().state, 'conflict');
    strictEqual(mailbox.writes.length, 3);
});

void test('manual opt-out suppresses the Exchange rule even if the first group activation has not run yet', async (t) => {
    const f = setup(t);
    f.approve(employee);
    f.act('start-group');
    f.act('stop', employee);
    await f.worker().run();
    strictEqual(f.row().exchange, 'waiting');
    f.status.ready = true;
    await f.worker().run();
    strictEqual(f.row().exchange, 'ready');
    strictEqual(f.boxes.get(employee)!.writes.length, 0);
    f.expire();
    await f.worker().run();
    strictEqual(f.row().exchange, 'none');
    deepStrictEqual(f.ex, [employee + '/exclude', employee + '/exclude', employee + '/revert']);
});

void test('a change after separate preparation stops before any Exchange exception', async (t) => {
    const f = setup(t);
    f.approve(employee);
    f.act('prepare', employee);
    await f.launch();
    strictEqual(f.row().state, 'prepared');
    const box = f.boxes.get(employee)!;
    box.data.signatures[0].html = '<div>Hand edit</div>';
    f.act('start', employee);
    await f.worker().run();
    strictEqual(f.row().state, 'conflict');
    strictEqual(f.ex.length, 0);
    strictEqual(box.data.newMessage, two.newMessage);
    strictEqual(box.writes.length, 2);
});

void test('recheck of a rejected OM copy is read-only and requires the entire approved result', async (t) => {
    const f = setup(t);
    const email = PILOT_EMAIL;
    const box = f.boxes.get(email)!;
    box.data.signatures[0].html = '<a class="OWAAutoLink" href="mailto:a@example.org">A</a>';
    f.capture(email);
    f.approve(email);
    f.act('prepare', email);
    await f.launch(email);
    const [job] = readControl(f.settings).jobs;
    const receipt = readReceipt(f.settings, job);
    strictEqual(receipt.state, 'prepared');
    // Simulate a previous worker rejecting Outlook's prefixed class after PATCH.
    delete receipt.prepared;
    receipt.failedBaseline = job.baseline;
    receipt.state = 'conflict';
    saveReceipt(f.settings, receipt);
    const copy = box.data.signatures.pop()!;
    const stored =
        '<div>' +
        copy.html.replace('OWAAutoLink', 'x_OWAAutoLink').replace(' data-hagemann-pf="2027"', '') +
        '</div>';
    await f.launch(email); // missing copy
    strictEqual(readReceipt(f.settings, job).state, 'conflict');
    box.data.signatures.unshift(copy);
    copy.html = stored.replace('mailto:a', 'mailto:b');
    await f.launch(email);
    strictEqual(readReceipt(f.settings, job).state, 'conflict');
    copy.html = stored;
    box.data.replyAndForward = 'PF26';
    await f.launch(email);
    strictEqual(readReceipt(f.settings, job).state, 'conflict');
    box.data.replyAndForward = 'OM';
    box.data.signatures[1].rtf += '!';
    await f.launch(email);
    strictEqual(readReceipt(f.settings, job).state, 'conflict');
    box.data.signatures[1].rtf = original.signatures[0].rtf;
    f.advance(300_001);
    await f.worker().run();
    strictEqual(f.row(email).state, 'prepared');
    strictEqual(f.row(email).digest, job.baseline);
    strictEqual(readReceipt(f.settings, job).failedBaseline, undefined);
    strictEqual(ownsPilot(f.settings), false);
    deepStrictEqual(f.ex, []);
    strictEqual(box.writes.length, 1);
    strictEqual(box.data.newMessage, 'OM');
    strictEqual(box.data.replyAndForward, 'OM');
});

void test('an individually started job verifies a prefixed copy before resuming the Exchange gate', async (t) => {
    const f = setup(t);
    const box = f.boxes.get(employee)!;
    box.data.replyAndForward = box.data.newMessage;
    box.data.signatures[0].html = '<div id="x_x_Signature">Hello</div>';
    f.capture(employee);
    f.approve(employee);
    f.act('start', employee);
    // Reproduce a previous worker's failed comparison after saving only the copy.
    const [job] = readControl(f.settings).jobs;
    const copy = groupPlan(box.data).signatures.at(-1)!;
    copy.html =
        '<div>' +
        copy.html.replace('x_x_', 'x_x_x_').replace(' data-hagemann-pf="2027"', '') +
        '</div>';
    box.data.signatures.push(copy);
    saveReceipt(f.settings, {
        id: job.id,
        copyStarted: true,
        failedBaseline: job.baseline,
        state: 'conflict',
        exchange: 'none',
    });
    const stored = copy.html;
    copy.html = stored.replace('Hello', 'Hand edit');
    await f.launch();
    strictEqual(readReceipt(f.settings, job).state, 'conflict');
    deepStrictEqual(f.ex, []);
    copy.html = stored;
    f.advance(300_001);
    await f.worker().run();
    strictEqual(f.row().state, 'prepared');
    strictEqual(f.row().digest, job.baseline);
    deepStrictEqual(f.ex, []);
    await f.worker().run();
    strictEqual(f.row().state, 'exchange');
    deepStrictEqual(f.ex, [employee + '/exclude']);
    strictEqual(box.writes.length, 0);
    f.status.ready = true;
    await f.worker().run();
    strictEqual(f.row().state, 'active');
    strictEqual(box.data.newMessage, copy.name);
    strictEqual(box.data.replyAndForward, copy.name);
    f.expire();
    await f.worker().run();
    strictEqual(f.row().state, 'restored');
    strictEqual(box.data.newMessage, 'OM');
    strictEqual(box.data.replyAndForward, 'OM');
    strictEqual(box.writes.length, 2);
});

void test('atomic approvals, dynamic audience, Slovak preview and isolated pilots', async (t) => {
    const f = setup(t);
    const { admin, row, act, boxes, approve, launch, status, worker } = f;
    const snapshot = admin.preview(row(slovak).digest!)!;
    ok(snapshot.planned?.signatures.at(-1)?.preview.includes(PF_SK_URL));
    ok(!JSON.stringify(snapshot).includes(PF_URL));
    strictEqual(row(LUCIE_EMAIL).state, 'pilot');
    throws(() => act('approve', employee, LUCIE_EMAIL));
    strictEqual(row().approved, false);
    throws(() => act('verify', employee, PILOT_EMAIL));
    throws(() =>
        admin.command({
            action: 'group-pf',
            revision: 0,
            operation: 'start-group',
            targets: [],
            extra: true,
        }),
    );
    act('start-group');
    throws(() =>
        admin.command({ action: 'group-pf', revision: 0, operation: 'stop-group', targets: [] }),
    );
    strictEqual(await launch(), false);
    strictEqual(await launch(LUCIE_EMAIL), false);
    approve(employee);
    strictEqual(await launch(employee, ids.get(slovak)), false);
    await launch();
    strictEqual(row().state, 'exchange');
    strictEqual(boxes.get(employee)!.data.newMessage, 'OM');
    strictEqual(boxes.get(employee)!.writes.length, 2);
    f.roster(slovak);
    strictEqual(admin.preview(snapshot.original.digest), undefined);
    f.roster();
    approve(slovak);
    status.ready = true;
    await launch(slovak);
    await worker().run();
    strictEqual(row().state, 'active');
    strictEqual(row(slovak).state, 'active');
    strictEqual(boxes.get(slovak)!.data.newMessage, 'OM PF 2027 SK');
    strictEqual(boxes.get(employee)!.data.replyAndForward, 'Krátký PF 2027');
    ok(!/secret-|encrypted-|<html>/.test(JSON.stringify(admin.dashboard())));
    for (const email of [LUCIE_EMAIL, FORMS_EMAIL, PILOT_EMAIL])
        strictEqual(boxes.get(email)!.writes.length, 0);
    act('stop-group');
    await worker().run();
    strictEqual(row().state, 'restored');
    strictEqual(row(slovak).state, 'restored');
    strictEqual(boxes.get(employee)!.data.replyAndForward, 'Krátký');
    strictEqual(boxes.get(slovak)!.data.signatures.length, 3);
    ok(!f.ex.some((s) => s.endsWith('/revert')));
});

void test('OM needs individual copy review, suppresses the add-in through expiry and leaves PF26 and RTF unchanged', async (t) => {
    const f = setup(t);
    const email = PILOT_EMAIL;
    f.status.ready = true;
    f.approve(email);
    f.act('start-group');
    await f.launch(email);
    strictEqual(f.row(email).state, 'approved');
    throws(() => f.act('start', email));
    f.act('prepare', email);
    await f.worker().run();
    strictEqual(f.row(email).state, 'prepared');
    strictEqual(ownsPilot(f.settings), false);
    f.act('start', email);
    await f.worker().run();
    strictEqual(ownsPilot(f.settings), true);
    strictEqual(f.row(email).state, 'active');
    f.expire(); // No Outlook launch, stale roster and a fresh worker after a restart.
    await f.worker().run();
    strictEqual(f.row(email).state, 'restored');
    const data = f.boxes.get(email)!.data;
    deepStrictEqual({ ...data, signatures: data.signatures.slice(0, 2) }, original);
    strictEqual(data.signatures.length, 3);
    strictEqual(ownsPilot(f.settings), true);
    ok(f.ex.includes(email + '/revert'));
    ok(f.row(email).connected);
    throws(() => f.act('start', email));
});

void test('OM restores without Outlook or a current Exchange check and retries a failed renewal', async (t) => {
    const f = setup(t);
    const email = PILOT_EMAIL;
    const box = f.boxes.get(email)!;
    f.approve(email);
    f.act('prepare', email);
    await f.launch(email);
    f.status.ready = true;
    f.act('start', email);
    await f.worker().run();
    strictEqual(f.row(email).state, 'active');
    f.advance(600_001);
    f.status.ready = false;
    await f.worker().run();
    strictEqual(f.row(email).exchange, 'waiting');
    strictEqual(box.data.newMessage, 'OM PF 2027');
    strictEqual(box.data.replyAndForward, 'OM PF 2027');
    f.expire();
    f.status.auth = false;
    await f.worker().run();
    strictEqual(f.row(email).state, 'restoring');
    f.status.auth = true;
    f.advance(60_001);
    await f.worker().run();
    strictEqual(f.row(email).state, 'restored');
    strictEqual(f.row(email).exchange, 'reverting');
    strictEqual(box.data.newMessage, 'OM');
    strictEqual(box.data.replyAndForward, 'OM');
    deepStrictEqual(box.data.signatures.slice(0, 2), original.signatures);
    strictEqual(box.data.signatures[2].name, 'OM PF 2027');
    strictEqual(ownsPilot(f.settings), true);
    await f.worker().run();
    strictEqual(box.writes.length, 3);
    strictEqual(f.boxes.get(employee)!.writes.length, 0);
    strictEqual(f.boxes.get(LUCIE_EMAIL)!.writes.length, 0);
});

void test('outage does not remove a member. Confirmed departure restores before reverting Exchange and deleting delegation', async (t) => {
    const f = setup(t);
    f.approve(employee);
    f.act('start', employee);
    f.status.ready = true;
    await f.launch();
    f.advance(91 * 60_000);
    await f.worker().run();
    strictEqual(f.row().state, 'active');
    f.roster(employee);
    f.status.auth = false;
    await f.worker().run();
    strictEqual(f.row().state, 'restoring');
    ok(!f.ex.includes(employee + '/revert'));
    ok(!JSON.stringify(f.admin.dashboard()).includes('private'));
    f.status.auth = true;
    f.advance(61_000);
    await f.worker().run();
    strictEqual(f.row().state, 'disconnected');
    strictEqual(f.row().connected, false);
    strictEqual(f.boxes.get(employee)!.data.newMessage, 'OM');
    ok(f.ex.includes(employee + '/revert'));
    const control = readControl(f.settings);
    strictEqual(readReceipt(f.settings, control.jobs[0]).sealed, undefined);
});

void test('hand edits and a recycled email block restoration, never overwrite a changed mailbox', async (t) => {
    for (const reassign of [true, false]) {
        const f = setup(t);
        f.status.ready = true;
        f.approve(employee);
        f.act('start', employee);
        await f.launch();
        if (reassign) f.roster('', employee);
        else f.boxes.get(employee)!.data.replyAndForward = 'OM';
        f.act('stop', employee);
        await f.worker().run();
        strictEqual(f.row().state, 'conflict');
        strictEqual(f.boxes.get(employee)!.writes.length, 3);
        ok(!f.ex.includes(employee + '/revert'));
    }
});

void test('stale approvals and mismatched Slovak identity fail closed. No ordinary group read asks for a write token', async (t) => {
    const f = setup(t);
    f.settings.slovakOid = 'invalid';
    throws(() => f.act('approve', slovak));
    f.act('verify', employee);
    const old = f.row().digest;
    f.boxes.get(employee)!.data.signatures[0].text = 'Updated';
    f.capture(employee);
    strictEqual(f.admin.preview(old!), undefined);
    f.act('approve', employee);
    strictEqual(f.row().verified, false);
    throws(() => f.act('start', employee));
    const sync = groupSync(
        f.settings.directory,
        f.settings.roster,
        () => Promise.reject(new Error('unexpected')),
        undefined,
        f.settings.clock,
        undefined,
        undefined,
        f.worker(),
    );
    await sync('sso', ids.get(employee)!, employee);
    strictEqual(f.row().connected, true);
    strictEqual(f.boxes.get(employee)!.writes.length, 0);
});

void test('lost activation response reconciles after restart without duplicating copies. Manual stop persists', async (t) => {
    const f = setup(t);
    const box = f.boxes.get(employee)!;
    f.status.ready = true;
    f.approve(employee);
    f.act('start-group');
    box.options.lose = 3;
    await f.launch();
    strictEqual(f.row().state, 'error');
    f.advance(61_000);
    await f.worker().run();
    strictEqual(f.row().state, 'active');
    strictEqual(box.writes.length, 3);
    f.act('stop', employee);
    await f.worker().run();
    await f.worker().run();
    strictEqual(f.row().state, 'restored');
    strictEqual(box.writes.length, 4);
    strictEqual(box.data.newMessage, 'OM');
    f.act('disconnect', employee);
    await f.worker().run();
    strictEqual(f.row().connected, false);
});

const jpeg = '/9j/2Q==';
const jpegSha256 = createHash('sha256').update(Buffer.from(jpeg, 'base64')).digest('hex');
const pngBase64 =
    'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNgYAAAAAMAASsJTYQAAAAASUVORK5CYII=';

function setupLogo(t: TestContext) {
    const f = setup(t);
    const box = f.boxes.get(employee)!;
    box.data.signatures[0].html =
        '<p>Test<img width="237" height="57" src="data:image/jpg;base64,' + jpeg + '"></p>';
    box.data.replyAndForward = box.data.newMessage;
    f.capture(employee);
    f.act('approve', employee);
    const [job] = readControl(f.settings).jobs;
    const draft = join(f.settings.roster, 'logo-draft-' + job.baseline + '.json');
    writeFileSync(draft, JSON.stringify({ jpegSha256, pngBase64 }));
    const { target } = logoPlan(f.settings, job, box.data);
    const approval = join(f.settings.roster, 'logo-approval-' + job.id + '.json');
    const grant = {
        id: job.id,
        oid: job.oid,
        email: job.email,
        baseline: job.baseline,
        target,
        until: f.settings.clock() + 900_000,
    };
    return { f, box, job, draft, approval, grant };
}

void test('a personal PNG base survives PF expiry, without the proposal or operator files', async (t) => {
    const { f, box, job, draft, approval, grant } = setupLogo(t);
    const legacy = structuredClone(box.data);
    await f.launch();
    strictEqual(box.writes.length, 0);
    writeFileSync(approval, JSON.stringify(grant));
    await f.worker().run();
    const receipt = readReceipt(f.settings, job);
    strictEqual(receipt.logo?.installed, f.row().digest);
    strictEqual(f.row().verified, false);
    strictEqual(box.data.newMessage, 'OM PNG');
    strictEqual(box.data.replyAndForward, 'OM PNG');
    deepStrictEqual(f.ex, []);
    const personal = structuredClone(box.data);
    await f.worker().run();
    strictEqual(box.writes.length, 2);
    rmSync(approval);
    rmSync(draft);
    f.act('verify', employee);
    f.act('start', employee);
    await f.worker().run();
    strictEqual(f.row().state, 'exchange');
    strictEqual(box.data.newMessage, 'OM PNG');
    f.status.ready = true;
    await f.worker().run();
    strictEqual(f.row().state, 'active');
    strictEqual(box.data.newMessage, 'OM PNG PF 2027');
    strictEqual(box.data.replyAndForward, 'OM PNG PF 2027');
    ok(box.data.signatures.at(-1)?.html.includes(pngBase64));
    strictEqual(box.data.signatures.at(-1)?.html.split(PF_URL).length, 2);
    f.expire();
    await f.worker().run();
    strictEqual(f.row().state, 'restored');
    deepStrictEqual({ ...box.data, signatures: box.data.signatures.slice(0, -1) }, personal);
    deepStrictEqual(box.data.signatures.slice(0, legacy.signatures.length), legacy.signatures);
    ok(!personal.signatures.at(-1)?.html.includes(PF_URL));
});

void test('PNG conflict recovery only reads until one intact approved copy is verified', async (t) => {
    const { f, box, job, approval, grant } = setupLogo(t);
    await f.launch();
    const copy = logoPlan(f.settings, job, box.data).plan.signatures.at(-1)!;
    writeFileSync(approval, JSON.stringify(grant));
    saveReceipt(f.settings, {
        ...readReceipt(f.settings, job),
        logo: { target: grant.target },
        state: 'conflict',
        failedBaseline: job.baseline,
    });
    const receipt = () => readReceipt(f.settings, job);
    await f.launch();
    strictEqual(receipt().state, 'conflict');
    box.data.signatures.push({ ...copy, html: copy.html + 'edited' });
    await f.launch();
    strictEqual(receipt().state, 'conflict');
    box.data.signatures.pop();
    box.data.signatures.push({ ...copy, html: '<div>' + copy.html + '</div>' });
    box.data.replyAndForward = '';
    await f.launch();
    strictEqual(receipt().state, 'conflict');
    box.data.replyAndForward = box.data.newMessage;
    await f.worker().run();
    strictEqual(receipt().logo?.prepared, undefined);
    f.advance(300_001);
    await f.worker().run();
    ok(receipt().logo?.prepared);
    strictEqual(receipt().failedBaseline, undefined);
    strictEqual(box.writes.length, 0);
    await f.worker().run();
    strictEqual(receipt().logo?.installed, f.row().digest);
    strictEqual(box.writes.length, 1);
    strictEqual(box.data.newMessage, 'OM PNG');
    strictEqual(box.data.replyAndForward, 'OM PNG');
    deepStrictEqual(f.ex, []);
});

void test('personal logo approval is scoped to one owner, one version, one plan and a deadline', async (t) => {
    const { f, box, approval, grant } = setupLogo(t);
    for (const change of [
        { oid: ids.get(slovak) },
        { email: slovak },
        { until: f.settings.clock() },
        { baseline: 'a'.repeat(64) },
        { target: 'b'.repeat(64) },
    ]) {
        writeFileSync(approval, JSON.stringify({ ...grant, ...change }));
        await f.launch();
        deepStrictEqual(box.writes, []);
        deepStrictEqual(f.ex, []);
    }
    strictEqual(f.row().state, 'conflict');
});

void test('uncertain personal switch reconciles on restart without rewriting the copy or starting PF', async (t) => {
    const { f, box, approval, grant } = setupLogo(t);
    writeFileSync(approval, JSON.stringify(grant));
    box.options.lose = 2;
    await f.launch();
    strictEqual(box.writes.length, 2);
    throws(() => f.act('verify', employee));
    f.advance(60_001);
    await f.worker().run();
    strictEqual(box.data.replyAndForward, 'OM PNG');
    strictEqual(box.writes.length, 2);
    strictEqual(f.row().state, 'review');
    deepStrictEqual(f.ex, []);
});

void test('a logo draft is bound to the reviewed original and never enters PF copies or writes', async (t) => {
    const f = setup(t);
    const box = f.boxes.get(employee)!;
    const image =
        '<img width="112" alt="Test" src="data:image/jpg;base64,' + jpeg + '" height="26" />';
    box.data.signatures[0].html =
        '<p>data:image/jpeg;base64,' +
        jpeg +
        '</p>' +
        image +
        '<img src="data:image/jpeg;base64,AAAA">';
    box.data.signatures[2].html = '<b>Reply</b>' + image;
    f.capture(employee);
    const hash = f.row().digest!;
    const path = join(f.settings.roster, 'logo-draft-' + hash + '.json');
    const originalView = f.admin.preview(hash)!;
    ok(originalView.planned);
    strictEqual(originalView.logoDraft, undefined);
    writeFileSync(path, JSON.stringify({ jpegSha256, pngBase64 }));
    const changed = image.replace('image/jpg;base64,' + jpeg, 'image/png;base64,' + pngBase64);
    const { logoDraft, ...campaignView } = f.admin.preview(hash)!;
    deepStrictEqual(campaignView, originalView);
    deepStrictEqual(logoDraft, {
        newMessage:
            '<p>data:image/jpeg;base64,' +
            jpeg +
            '</p>' +
            changed +
            '<img src="data:image/jpeg;base64,AAAA" />',
        replyAndForward: '<b>Reply</b>' + changed,
    });
    ok(!JSON.stringify(f.admin.dashboard()).includes(pngBase64));
    f.approve(employee);
    f.act('prepare', employee);
    await f.launch();
    strictEqual(f.row().state, 'prepared');
    ok(!JSON.stringify(box.writes).includes(pngBase64));
    ok(!JSON.stringify(box.data).includes(pngBase64));
    deepStrictEqual(f.admin.preview(hash)?.logoDraft, logoDraft);
});

void test('a bad, mismatched or stale draft leaves the ordinary signature comparison intact', (t) => {
    const f = setup(t);
    const box = f.boxes.get(employee)!;
    box.data.signatures[0].html = '<img src="data:image/jpeg;base64,/9j/2Q==">';
    box.data.replyAndForward = '';
    f.capture(employee);
    const hash = f.row().digest!;
    const path = join(f.settings.roster, 'logo-draft-' + hash + '.json');
    const normal = f.admin.preview(hash)!;
    for (const invalid of [
        '{',
        'x'.repeat(1024 * 1024 + 1),
        JSON.stringify({ jpegSha256: 'a'.repeat(64), pngBase64 }),
        JSON.stringify({ jpegSha256, pngBase64: pngBase64 + '" onload="x' }),
        JSON.stringify({ jpegSha256, pngBase64: pngBase64.replace('iVBO', 'AAAA') }),
        JSON.stringify({ jpegSha256, pngBase64: 'iVBORw0KGgo=' }),
        JSON.stringify({ jpegSha256, pngBase64: pngBase64 + 'AAAA'.repeat(180_000) }),
    ]) {
        writeFileSync(path, invalid);
        deepStrictEqual(f.admin.preview(hash), normal);
    }
    writeFileSync(path, JSON.stringify({ jpegSha256, pngBase64 }));
    const preview = f.admin.preview(hash)!;
    ok(preview.logoDraft?.newMessage?.includes(pngBase64));
    strictEqual(preview.logoDraft?.replyAndForward, undefined);
    box.data.signatures[0].text = 'Changed';
    f.capture(employee);
    strictEqual(f.admin.preview(hash), undefined);
    strictEqual(f.admin.preview(f.row().digest!)?.logoDraft, undefined);
});
