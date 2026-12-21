import { deepStrictEqual, rejects, strictEqual } from 'node:assert/strict';
import { mkdtempSync, readFileSync, readdirSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { test, type TestContext } from 'node:test';
import { FORMS_EMAIL, PILOT_EMAIL } from '@outlook-signature-manager/shared';
import { syncDirectory } from '../src/admin/sync.js';
import { groupId, groupMembers } from '../src/signatures/directory.js';

const pilot = '11111111-1111-1111-1111-111111111111';
const forms = '22222222-2222-2222-2222-222222222222';
const employee = 'abcdef01-3333-3333-3333-333333333333';
const tenant = '44444444-4444-4444-4444-444444444444';
const client = {
    tenant,
    client: '55555555-5555-5555-5555-555555555555',
    tokenUrl: `https://login.microsoftonline.com/${tenant}/oauth2/v2.0/token`,
    assertion: () => Promise.resolve('test-only'),
};
const endpoint = `https://graph.microsoft.com/v1.0/groups/${groupId}/members`;
const initial = endpoint + '?$select=id,displayName,mail&$count=true';
const next = endpoint + '?$skiptoken=another';
const user = {
    '@odata.type': '#microsoft.graph.user',
    id: employee.toUpperCase(),
    mail: 'Test@Example.org',
    displayName: ' Example ',
};
const token = { access_token: 'test-token' };

function fixture(t: TestContext) {
    const folder = mkdtempSync(join(tmpdir(), 'sync-test-'));
    t.after(() => rmSync(folder, { recursive: true, force: true }));
    const path = join(folder, 'roster.json');
    writeFileSync(path, 'previous');
    const calls: string[] = [];
    function run(...replies: unknown[]) {
        return syncDirectory(folder, groupId, pilot, forms, {
            client,
            request(input, options) {
                if (typeof input !== 'string') throw new Error('Expected a URL string');
                calls.push(input);
                strictEqual(options?.redirect, 'error');
                if (input === client.tokenUrl) {
                    strictEqual(options.method, 'POST');
                    const form = options.body as URLSearchParams;
                    strictEqual(form.get('grant_type'), 'client_credentials');
                    strictEqual(form.get('scope'), 'https://graph.microsoft.com/.default');
                    strictEqual(form.get('client_assertion'), 'test-only');
                } else {
                    strictEqual(
                        new Headers(options.headers).get('authorization'),
                        'Bearer test-token',
                    );
                }
                const reply = replies.shift();
                if (reply instanceof Error) return Promise.reject(reply);
                return Promise.resolve(reply instanceof Response ? reply : Response.json(reply));
            },
        });
    }
    return { folder, calls, run, contents: () => readFileSync(path, 'utf8') };
}

void test('sync reads all direct user pages, merges assigned pilots and stores only directory fields', async (t) => {
    const { run, calls, contents, folder } = fixture(t);
    const result = await run(
        token,
        {
            '@odata.count': 3,
            '@odata.nextLink': next,
            value: [user, { '@odata.type': '#microsoft.graph.group' }],
        },
        { value: [{ ...user, id: pilot, mail: PILOT_EMAIL, displayName: 'Pilot' }] },
    );
    deepStrictEqual(calls, [client.tokenUrl, initial, next]);
    strictEqual(result.memberCount, 2);
    strictEqual(result.total, 3);
    deepStrictEqual(JSON.parse(contents()), {
        groupId,
        syncedAt: result.syncedAt,
        memberCount: 2,
        members: [
            { oid: employee, email: 'test@example.org', name: 'Example', inGroup: true },
            { oid: pilot, email: PILOT_EMAIL, name: 'Pilot', inGroup: true },
            { oid: forms, email: FORMS_EMAIL, name: 'Formuláře HAGEMANN', inGroup: false },
        ],
    });
    deepStrictEqual(
        groupMembers(folder, Date.now()),
        new Map([
            ['test@example.org', { oid: employee, name: 'Example' }],
            [PILOT_EMAIL, { oid: pilot, name: 'Pilot' }],
        ]),
    );
    const empty = await run(token, { '@odata.count': 0, value: [] });
    strictEqual(empty.memberCount, 0);
    strictEqual(empty.total, 2);
    strictEqual(contents().includes('test@example.org'), false);
    deepStrictEqual(groupMembers(folder, Date.now()), new Map());
    deepStrictEqual(readdirSync(folder), ['roster.json']);
});

void test('the two supplemental mailboxes can independently join and leave the group', async (t) => {
    const { run, folder } = fixture(t);
    const both = [
        { ...user, id: forms, mail: FORMS_EMAIL },
        { ...user, id: pilot, mail: PILOT_EMAIL },
    ];
    for (const value of [both, [both[0]], [both[1]], []]) {
        const result = await run(token, { '@odata.count': value.length, value });
        strictEqual(result.total, 2);
        deepStrictEqual(
            groupMembers(folder, Date.now()),
            new Map(value.map(({ id, mail }) => [mail, { oid: id, name: 'Example' }])),
        );
    }
});

void test('foreign continuations, repeated pages, incomplete and inconsistent profiles retain the last snapshot', async (t) => {
    const { run, calls, contents, folder } = fixture(t);
    const page = { '@odata.count': 1, value: [user] };
    for (const link of ['https://example.org/', endpoint + '/other', initial, null, '']) {
        calls.length = 0;
        await rejects(run(token, { ...page, '@odata.nextLink': link }), /Directory sync/);
        deepStrictEqual(calls, [client.tokenUrl, initial]);
    }
    for (const invalid of [
        { value: [user] },
        { ...page, '@odata.count': 2 },
        { ...page, value: [{ ...user, mail: null }] },
        { ...page, value: [{ ...user, displayName: '' }] },
        { ...page, value: [{ ...user, id: forms }] },
        { ...page, value: [{ ...user, mail: PILOT_EMAIL }] },
        { '@odata.count': 2, value: [user, user] },
    ])
        await rejects(run(token, invalid), /Directory sync/);
    await rejects(
        run(token, { ...page, '@odata.nextLink': next }, new Response('private', { status: 403 })),
        /^Error: Directory sync: Graph HTTP 403$/,
    );
    await rejects(run(new Error('private')), /^Error: Directory sync: unavailable$/);
    await rejects(
        syncDirectory(folder, tenant, pilot, forms, {
            client,
            request: () => Promise.reject(new Error('must not fetch')),
        }),
        /invalid response or configuration/,
    );
    strictEqual(contents(), 'previous');
    deepStrictEqual(readdirSync(folder), ['roster.json']);
});
