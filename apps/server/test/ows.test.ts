import { deepStrictEqual, ok, rejects, strictEqual } from 'node:assert/strict';
import { test } from 'node:test';
import { LUCIE_EMAIL, PILOT_EMAIL } from '@outlook-signature-manager/shared';
import { readLucie, readMember, readRoaming } from '../src/roaming/ows.js';

const list = { name: 'ROAMING_SIGNATURE_LIST', scope: PILOT_EMAIL, value: 'OM,PF26' };
const newMail = {
    name: 'roaming_new_signature',
    secondaryKey: 'Roaming_New_Signature',
    scope: PILOT_EMAIL,
    value: 'OM',
};
const reply = { name: 'roaming_reply_signature', scope: PILOT_EMAIL, value: 'OM' };
const index = [reply, list, newMail];
const base = { name: 'OM', scope: PILOT_EMAIL, parentSetting: 'roaming_signature_list' };
const html = { ...base, secondaryKey: 'htm', value: ' <p>Žluťoučký kůň</p>\r\n' };
const text = { ...base, secondaryKey: 'txt', value: '  Podpis\r\n\n' };
const rtf = { ...base, secondaryKey: 'rtf', value: '{\\rtf1 ' + 'X'.repeat(100_000) + '}' };
const om = [text, rtf, html];
const image = `<img src="data:image/png;base64,${'AAAA'.repeat(80_000)}">`;
const pf = [
    { ...html, name: 'PF26', value: image },
    { ...text, name: 'PF26' },
];
const failed = { message: 'Outlook roaming signature read failed' };

function fixture(...responses: unknown[]) {
    const calls: Parameters<typeof fetch>[] = [];
    const request: typeof fetch = (...args) => {
        calls.push(args);
        const next = responses.shift();
        return Promise.resolve(next instanceof Response ? next : Response.json(next));
    };
    return { request, calls };
}

void test('reads only the pilot using three fixed GETs, preserving formats, inline images and defaults', async () => {
    const { request, calls } = fixture(index, om, pf);
    const result = await readRoaming('test-token', request);
    deepStrictEqual(result, {
        newMessage: 'OM',
        replyAndForward: 'OM',
        signatures: [
            { name: 'OM', html: html.value, text: text.value, rtf: rtf.value },
            { name: 'PF26', html: image, text: text.value },
        ],
    });
    const url = `https://outlook.office.com/ows/${PILOT_EMAIL}/v1/OutlookCloudSettings/settings?settingname=`;
    deepStrictEqual(
        calls.map(([input]) => input),
        [
            url + 'roaming_signature_list,roaming_new_signature,roaming_reply_signature',
            url + 'OM',
            url + 'PF26',
        ],
    );
    for (const [i, [, init]] of calls.entries()) {
        strictEqual(init?.method, 'GET');
        strictEqual(init.body, undefined);
        strictEqual(init.credentials, 'omit');
        strictEqual(init.redirect, 'error');
        strictEqual(init.cache, 'no-store');
        ok(init.signal instanceof AbortSignal);
        deepStrictEqual(init.headers, {
            Authorization: 'Bearer test-token',
            ...(i > 0 && { 'x-islargesetting': 'true' }),
        });
    }
});

void test('read diagnostics classify failures without retaining response content', async () => {
    const oversized = () => Response.json([], { headers: { 'content-length': '2097153' } });
    for (const [issue, responses] of [
        ['access', [new Response('private', { status: 403 })]],
        ['throttled', [new Response('private', { status: 429 })]],
        ['http', [new Response('private', { status: 503 })]],
        ['response', [new Response('private')]],
        ['response-shape', [{ secret: 'private' }]],
        ['record-count', [index, [...om, html]]],
        ['index-size', [oversized()]],
        ['default-size', [index, oversized()]],
        ['unused-size', [index, om, oversized()]],
        ['default-size', [[{ ...reply, value: 'PF26' }, list, newMail], om, oversized()]],
        ['index', [[{ ...list, scope: 'private' }]]],
        ['missing-settings', [[list, newMail]]],
        ['names', [[{ ...list, value: 'OM,OM' }, newMail, reply]]],
        ['defaults', [[list, newMail, { ...reply, value: 'private' }]]],
        ['signature', [index, [html, { ...text, name: 'private' }]]],
        ['missing-formats', [index, [html]]],
    ] as const) {
        await rejects(readRoaming('private', fixture(...responses).request), { ...failed, issue });
    }
    await rejects(
        readRoaming('private', () => Promise.reject(new Error('private'))),
        {
            ...failed,
            issue: 'request',
        },
    );
});

void test('uses the pinned order and keeps different new and reply defaults', async () => {
    const { request } = fixture(
        [{ ...list, value: 'PF26,OM' }, { ...newMail, value: 'PF26' }, reply],
        om,
        pf,
    );
    const result = await readRoaming('token', request);
    strictEqual(result.newMessage, 'PF26');
    strictEqual(result.replyAndForward, 'OM');
    deepStrictEqual(
        result.signatures.map((s) => s.name),
        ['OM', 'PF26'],
    );
});

void test('stops before reading any signature if the list, scope or defaults are ambiguous', async () => {
    for (const invalid of [
        null,
        { value: index },
        [list, newMail],
        [list, newMail, { ...newMail, name: newMail.name.toUpperCase() }],
        [...index, reply],
        [list, newMail, { ...reply, scope: 'other@example.test' }],
        [list, newMail, { ...reply, value: 'unknown' }],
        [list, { ...newMail, value: '' }, reply],
        ...['OM', 'OM,OM', 'OM,PF26,new', 'OM,PF26&x=1', 'om,PF26'].map((value) => [
            { ...list, value },
            newMail,
            reply,
        ]),
    ]) {
        const { request, calls } = fixture(invalid, om, pf);
        await rejects(readRoaming('token', request), failed);
        strictEqual(calls.length, 1);
    }
});

void test('rejects incomplete or conflicting formats, including an invalid second signature', async () => {
    for (const invalid of [
        [html],
        [text, rtf],
        [html, text, html],
        [html, text, { ...rtf, secondaryKey: 'pdf' }],
        [html, text, { ...rtf, value: null }],
        [html, { ...text, value: '  ' }],
        [html, { ...text, scope: 'other@example.test' }],
        [html, { ...text, name: 'PF26' }],
        [{ ...html, parentSetting: 'other' }, text],
    ]) {
        const { request, calls } = fixture(index, invalid, pf);
        await rejects(readRoaming('token', request), failed);
        strictEqual(calls.length, 2);
    }
    await rejects(readRoaming('token', fixture(index, om, [pf[0]]).request), failed);
});

void test('fails closed without leaking token, server bodies or parsing errors', async () => {
    const { request, calls } = fixture(index, om, pf);
    for (const token of ['', 'token\r\nCookie: secret'])
        await rejects(readRoaming(token, request), failed);
    strictEqual(calls.length, 0);
    await rejects(
        readRoaming('token', () => Promise.reject(new Error('secret'))),
        failed,
    );
    for (const bad of [
        Response.redirect('https://other.example.test/'),
        new Response('secret', { status: 401 }),
        Response.json(index, { status: 206 }),
        new Response('{"secret":'),
        new Response(new Uint8Array([0xff])),
        Response.json(index, { headers: { 'content-length': '9999999' } }),
    ])
        await rejects(readRoaming('token', fixture(bad, om, pf).request), failed);
});

void test('cancels a streamed response exceeding the byte limit even without content-length', async () => {
    let cancelled = false;
    const stream = new ReadableStream<Uint8Array>({
        start(controller) {
            controller.enqueue(new Uint8Array(2 * 1024 * 1024));
            controller.enqueue(new Uint8Array(1));
        },
        cancel() {
            cancelled = true;
        },
    });
    await rejects(readRoaming('token', fixture(index, new Response(stream)).request), {
        ...failed,
        issue: 'default-size',
    });
    strictEqual(cancelled, true);
});

function lucieIndex(names: string, newMessage = '', replyAndForward = '') {
    return [
        { ...list, scope: LUCIE_EMAIL, value: names },
        { ...newMail, scope: LUCIE_EMAIL, value: newMessage },
        { ...reply, scope: LUCIE_EMAIL, value: replyAndForward },
    ];
}

function lucieParts(name: string, value = html.value) {
    return [
        { ...html, scope: LUCIE_EMAIL, name, value },
        { ...text, scope: LUCIE_EMAIL, name },
    ];
}

void test('Lucie reads only names from her own list, preserving order and disabled defaults', async () => {
    const first = 'Český podpis 1';
    const second = 'LK-PF';
    const { request, calls } = fixture(
        lucieIndex(first + ',' + second, '', second),
        lucieParts(first),
        lucieParts(second),
    );
    deepStrictEqual(await readLucie('lucie-token', request), {
        newMessage: '',
        replyAndForward: second,
        signatures: [first, second].map((name) => ({ name, html: html.value, text: text.value })),
    });
    const url = `https://outlook.office.com/ows/${LUCIE_EMAIL}/v1/OutlookCloudSettings/settings?settingname=`;
    deepStrictEqual(
        calls.map(([input]) => input),
        [
            url + 'roaming_signature_list,roaming_new_signature,roaming_reply_signature',
            url + '%C4%8Cesk%C3%BD%20podpis%201',
            url + 'LK-PF',
        ],
    );
    for (const [i, [, init]] of calls.entries()) {
        strictEqual(init?.method, 'GET');
        strictEqual(init.redirect, 'error');
        strictEqual(init.credentials, 'omit');
        deepStrictEqual(init.headers, {
            Authorization: 'Bearer lucie-token',
            ...(i > 0 && { 'x-islargesetting': 'true' }),
        });
    }
});

void test('only explicit empty values disable both defaults and allow an empty list for Lucie', async () => {
    const { request, calls } = fixture(lucieIndex(''));
    deepStrictEqual(await readLucie('token', request), {
        newMessage: '',
        replyAndForward: '',
        signatures: [],
    });
    strictEqual(calls.length, 1);
    for (const invalid of [
        ...[0, 1, 2].map((i) => lucieIndex('').filter((_, j) => i !== j)),
        lucieIndex('', 'LK'),
        lucieIndex('LK', '', 'other'),
        lucieIndex('LK', ' ', ''),
        lucieIndex('LK', 'lk', ''),
        lucieIndex('LK').map((item) => ({ ...item, value: null })),
    ]) {
        const attempt = fixture(invalid, lucieParts('LK'));
        await rejects(readLucie('token', attempt.request), failed);
        strictEqual(attempt.calls.length, 1);
    }
});

void test('rejects unsafe, reserved, duplicate and excessive names before any detail request', async () => {
    for (const names of [
        'LK,lk',
        'Český,C\u030ceský',
        'LK,',
        ',LK',
        'LK, LK',
        'LK,roaming_new_signature',
        'ROAMING_other',
        'LK&x=1',
        'LK?name=x',
        'LK#x',
        'LK%2Csecret',
        '../../path',
        'LK\n',
        '*',
        'X'.repeat(121),
        Array.from({ length: 11 }, (_, i) => 'S' + i).join(','),
    ]) {
        const { request, calls } = fixture(lucieIndex(names));
        await rejects(readLucie('token', request), failed);
        strictEqual(calls.length, 1);
    }
});

void test('the two readers reject mixed scopes and unbound signature records', async () => {
    const lucie = lucieIndex('OM,PF26', 'OM', 'OM');
    await rejects(readRoaming('token', fixture(lucie, om, pf).request), failed);
    await rejects(readLucie('token', fixture(index, om, pf).request), failed);
    await rejects(readRoaming('token', fixture(index, lucieParts('OM'), pf).request), failed);
    const [names, mail, replies] = lucieIndex('OM');
    for (const invalid of [
        [names, mail, reply],
        [{ ...names, parentSetting: 'other' }, mail, replies],
        [names, { ...mail, secondaryKey: 'txt' }, replies],
    ]) {
        const { request, calls } = fixture(invalid, lucieParts('OM'));
        await rejects(readLucie('token', request), failed);
        strictEqual(calls.length, 1);
    }
    const [htm, txt] = lucieParts('OM');
    for (const parts of [
        om,
        [htm, text],
        [htm],
        [htm, { ...txt, parentSetting: 'other' }],
        lucieParts('LK'),
    ]) {
        await rejects(readLucie('token', fixture(lucieIndex('OM'), parts).request), failed);
    }
});

void test('a large unused signature can share the mailbox budget without relaxing either default', async () => {
    const archived = 'x'.repeat(2 * 1024 * 1024);
    const read = (newMail: string, reply: string) =>
        readMember(
            LUCIE_EMAIL,
            'token',
            fixture(lucieIndex('A,B', newMail, reply), lucieParts('A'), lucieParts('B', archived))
                .request,
        );
    const backup = await read('A', 'A');
    strictEqual(backup.signatures[1]?.html, archived);
    strictEqual(backup.newMessage, 'A');
    strictEqual(backup.replyAndForward, 'A');
    for (const [first, second] of [
        ['B', 'A'],
        ['A', 'B'],
    ] as const) {
        await rejects(read(first, second), { ...failed, issue: 'default-size' });
    }
});

void test('rejects a combined response of exactly 4 MiB including the index', async () => {
    const settings = lucieIndex('A,B,C');
    const first = lucieParts('A', 'x'.repeat(1_500_000));
    const second = lucieParts('B', 'x'.repeat(1_500_000));
    const size = [settings, first, second, lucieParts('C', '')].reduce(
        (sum, records) => sum + Buffer.byteLength(JSON.stringify(records)),
        0,
    );
    const fill = 'x'.repeat(4 * 1024 * 1024 - size);
    const attempt = (last: string) =>
        readLucie('token', fixture(settings, first, second, lucieParts('C', last)).request);
    await rejects(attempt(fill), { ...failed, issue: 'total-size' });
    strictEqual((await attempt(fill.slice(1))).signatures.length, 3);
});

void test('uses the group member’s current list, even for the original pilot, with exact defaults', async () => {
    const first = 'Český podpis – Zákaznické oddělení';
    const second = 'Obchod & servis (objednavky+sk@hagemann.sk)';
    for (const email of ['member@hagemann.sk', 'test.member@hagemann.cz', PILOT_EMAIL]) {
        const scope = email.toUpperCase();
        const { request, calls } = fixture(
            [
                { ...list, scope, value: first + ',' + second },
                { ...newMail, scope, value: second },
                { ...reply, scope, value: first },
            ],
            om.map((part) => ({ ...part, scope, name: first })),
            pf.map((part) => ({ ...part, scope, name: second })),
        );
        deepStrictEqual(await readMember(email, 'token', request), {
            newMessage: second,
            replyAndForward: first,
            signatures: [
                { name: first, html: html.value, text: text.value, rtf: rtf.value },
                { name: second, html: image, text: text.value },
            ],
        });
        const prefix =
            'https://outlook.office.com/ows/' +
            email +
            '/v1/OutlookCloudSettings/settings?settingname=';
        deepStrictEqual(
            calls.map(([url]) => url),
            [
                prefix + 'roaming_signature_list,roaming_new_signature,roaming_reply_signature',
                prefix + encodeURIComponent(first),
                prefix + encodeURIComponent(second),
            ],
        );
        ok(calls.every(([, options]) => options?.method === 'GET' && options.redirect === 'error'));
    }
});

void test('group reads accept explicit empty settings but refuse missing defaults and incomplete or mixed records', async () => {
    const scope = 'member@hagemann.cz';
    const empty = index.map((row) => ({ ...row, value: '', scope }));
    deepStrictEqual(await readMember(scope, 'token', fixture(empty).request), {
        newMessage: '',
        replyAndForward: '',
        signatures: [],
    });
    const settings = index.map((row) => ({ ...row, scope }));
    const first = om.map((part) => ({ ...part, scope }));
    const second = pf.map((part) => ({ ...part, scope }));
    const noReply = fixture(
        [{ ...reply, scope, value: '' }, settings[1], settings[2]],
        first,
        second,
    );
    strictEqual((await readMember(scope, 'token', noReply.request)).replyAndForward, '');
    for (const bad of [empty.slice(1), index, [settings[0], settings[1], newMail]]) {
        const { request, calls } = fixture(bad, first, second);
        await rejects(readMember(scope, 'token', request), failed);
        strictEqual(calls.length, 1);
    }
    for (const bad of [second.slice(1), pf, first, [second[0], pf[1]]]) {
        const { request } = fixture(settings, first, bad);
        await rejects(readMember(scope, 'token', request), failed);
    }
});

void test('invalid member addresses cannot initiate an authenticated request', async () => {
    const { request, calls } = fixture();
    for (const email of [
        'Test@hagemann.cz',
        ' test@hagemann.cz',
        'test@hagemann.cz.invalid',
        'test@hagemann.cz/../other@hagemann.cz',
        'test%2fother@hagemann.cz',
        'test?query@hagemann.cz',
        'test#fragment@hagemann.cz',
        'test..other@hagemann.cz',
        'test@hagemann.sk\n',
        'x'.repeat(65) + '@hagemann.sk',
    ])
        await rejects(readMember(email, 'token', request), failed);
    strictEqual(calls.length, 0);
});
