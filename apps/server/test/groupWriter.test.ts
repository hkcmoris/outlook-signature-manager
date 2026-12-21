import { deepStrictEqual, ok, rejects, strictEqual, throws } from 'node:assert/strict';
import { test } from 'node:test';
import {
    FORMS_EMAIL,
    LUCIE_EMAIL,
    PF_HTML,
    PF_URL,
    PILOT_EMAIL,
} from '@outlook-signature-manager/shared';
import {
    activateLogoCopy,
    groupPlan,
    prepareGroupCopies,
    prepareLogoCopy,
    switchGroupDefaults,
    verifyStoredLogoCopy,
} from '../src/roaming/groupWriter.js';
import { sameHtml } from '../src/roaming/pfWriter.js';
import { fixture, mail, reply, original, two, short } from './groupMailbox.js';
const conflict = { message: 'conflict' };
const guard = () => undefined;
const sk = 'https://hagemann.cz/pf/sk.gif';

const address = 'tester@hagemann.cz';
const source = {
    name: 'Test',
    html: '<html><body>Test<!--[if vml]><v:imagedata src="data:image/jpg;base64,/9j/2Q=="/><![endif]--><img src="data:image/jpg;base64,/9j/2Q=="></body></html>',
    text: 'Test',
    rtf: '{\\rtf1 Test}',
};
const baseline = {
    newMessage: source.name,
    replyAndForward: source.name,
    signatures: [source, short],
};
const logo = {
    name: 'Test PNG',
    html: '<p>Test<img width="1" src="data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNgYAAAAAMAASsJTYQAAAAASUVORK5CYII="></p>',
    text: source.text,
};
const plan = {
    newMessage: logo.name,
    replyAndForward: logo.name,
    signatures: [...baseline.signatures, logo],
};

void test('only the expected Word to Outlook spacing and entities pass PNG verification', async () => {
    const text = '<span style="font-size:10pt;color:black">Tel.\u00a0\n+420</span>';
    const stored = '<span style="font-size:10pt; color:black">Tel.&nbsp; +420</span>';
    const planned = { ...logo, html: logo.html.replace('Test', text) };
    const expected = { ...plan, signatures: [...baseline.signatures, planned] };
    const { request, data, writes } = fixture(baseline, true, address);
    const html = '<div>' + logo.html.replace('Test', stored) + '</div>';
    data.signatures.push({ ...logo, html });
    const verify = () => verifyStoredLogoCopy(address, 'mock', baseline, expected, data, request);
    await verify();
    for (const change of [
        html.replace('420', '421'),
        html.replace('&nbsp;', ' '),
        html.replace('black', 'navy'),
        html.replace('iVBOR', 'iVBOS'),
    ]) {
        data.signatures[2].html = change;
        await rejects(verify(), conflict);
    }
    deepStrictEqual(writes, []);
});

void test('the PNG copy is prepared separately and becomes the permanent default after PF', async () => {
    const { request, data, writes, options } = fixture(baseline, false, address);
    const prepare = () => prepareLogoCopy(address, 'mock', baseline, plan, request, guard);
    const prepared = await prepare();
    deepStrictEqual(prepared, { ...baseline, signatures: plan.signatures });
    deepStrictEqual(await prepare(), prepared);
    strictEqual(writes.length, 2);
    const activate = () =>
        activateLogoCopy(address, 'mock', baseline, plan, prepared, request, guard);
    options.lose = 3;
    await rejects(activate(), { message: 'activate-network' });
    deepStrictEqual(await activate(), plan);
    strictEqual(writes.length, 3);
    deepStrictEqual(
        writes[2].map((r) => [r.name, r.value]),
        [
            [mail, logo.name],
            [reply, logo.name],
        ],
    );

    const pf = await prepareGroupCopies(address, 'mock', plan, request, guard);
    const change = (active: boolean) =>
        switchGroupDefaults(address, 'mock', plan, pf, active, request, guard);
    deepStrictEqual(await change(true), groupPlan(plan));
    deepStrictEqual(await change(false), pf);
    deepStrictEqual(data.signatures.slice(0, 3), plan.signatures);
    strictEqual(data.newMessage, logo.name);
    strictEqual(data.replyAndForward, logo.name);
});

void test('PNG activation resumes only known choices and refuses a changed original or copy', async () => {
    const { request, data, writes } = fixture(baseline, true, address);
    const prepared = await prepareLogoCopy(address, 'mock', baseline, plan, request, guard);
    const activate = (before: () => void = guard) =>
        activateLogoCopy(address, 'mock', baseline, plan, prepared, request, before);
    data.newMessage = logo.name;
    data.replyAndForward = short.name;
    await rejects(activate(), conflict);
    data.replyAndForward = source.name;
    data.signatures[0].rtf += '!';
    await rejects(activate(), conflict);
    data.signatures[0] = { ...source };
    data.signatures[2].html += '!';
    await rejects(activate(), conflict);
    data.signatures[2] = { ...logo };
    await rejects(
        activate(() => {
            throw new Error('stale');
        }),
        /stale/,
    );
    await rejects(
        activateLogoCopy(address, 'mock', baseline, plan, plan, request, guard),
        conflict,
    );
    strictEqual(writes.length, 1);
    deepStrictEqual(await activate(), plan);
    deepStrictEqual(
        writes[1].map((r) => [r.name, r.value]),
        [[reply, logo.name]],
    );
});

void test('a PNG plan cannot change originals, supply another format or redirect either default', async () => {
    const { request, writes } = fixture(baseline, true, address);
    const prepared = { ...baseline, signatures: plan.signatures };
    for (const invalid of [
        { ...plan, newMessage: source.name },
        { ...plan, replyAndForward: '' },
        { ...plan, signatures: [{ ...source, html: 'Changed' }, short, logo] },
        { ...plan, signatures: [...plan.signatures, { ...logo, name: 'Extra' }] },
        {
            newMessage: 'Other',
            replyAndForward: 'Other',
            signatures: [source, short, { ...logo, name: 'Other' }],
        },
        ...[
            { rtf: source.rtf },
            { text: 'Changed' },
            { html: logo.html + PF_HTML },
            { html: logo.html.replace('Test', 'PF 2027') },
            { html: logo.html.replace('image/png', 'image/jpeg') },
            { html: logo.html + logo.html },
            { html: logo.html.replace('<img', '<img src="https://example.test/other"') },
        ].map((extra) => ({ ...plan, signatures: [source, short, { ...logo, ...extra }] })),
    ]) {
        await rejects(
            prepareLogoCopy(address, 'mock', baseline, invalid, request, guard),
            conflict,
        );
        await rejects(
            activateLogoCopy(address, 'mock', baseline, invalid, prepared, request, guard),
            conflict,
        );
    }
    await rejects(
        prepareLogoCopy(
            address,
            'mock',
            { ...baseline, replyAndForward: short.name },
            plan,
            request,
            guard,
        ),
        conflict,
    );
    strictEqual(writes.length, 0);
});

void test('OWS can prefix one unreferenced Signature div ID exactly once', () => {
    const original = '<div id="x_x_x_x_Signature" style="margin:0px">Hello</div>';
    const result = '<div>' + original.replace('x_', 'x_x_') + '</div>';
    ok(sameHtml(result, original));
    for (const change of [
        result.replace('Hello', 'Edit'),
        result.replace('0px', '1px'),
        result.replace('x_', 'x_x_'),
        result.replace('x_x_', ''),
        result.replace('Signature', 'Signature2'),
    ])
        ok(!sameHtml(change, original));
    for (const html of [
        original.replace('Signature', 'Other'),
        original.replaceAll('div', 'span'),
        original + original,
        original + '<a href="#x_x_x_x_Signature">link</a>',
        original + '<a href="#x_x_x_x_x_Signature">link</a>',
    ])
        ok(!sameHtml('<div>' + html.replace('x_', 'x_x_') + '</div>', html));
});

void test('OWS prefixes a Word logo ID and its Outlook classes together only on PF copies', () => {
    const image = '<img src="data:image/png;base64,AAAA" id="x_x_obrázek_x0020_1" width="237">';
    const body =
        '<span class="x_spanWithBackgroundColor">Text</span>' +
        '<a href="https://example.org" class="x_x_x_OWAAutoLink">' +
        image +
        '</a>';
    function saved(html: string) {
        return (
            '<div>' +
            html
                .replace('x_x_obrázek', 'x_x_x_obrázek')
                .replace('x_spanWith', 'x_x_spanWith')
                .replace('x_x_x_OWA', 'x_x_x_x_OWA')
                .replace('<div data-hagemann-pf="2027">', '<div>') +
            '</div>'
        );
    }
    ok(sameHtml(saved(image + PF_HTML), image + PF_HTML));
    const expected = body + PF_HTML;
    const result = saved(expected);
    ok(sameHtml(result, expected));
    for (const change of [
        result.replace('Text', 'Edited'),
        result.replace('237', '238'),
        result.replace('AAAA', 'BBBB'),
        result.replace('example.org', 'example.net'),
        result.replace('x_x_x_obr', 'x_x_x_x_obr'),
        result.replace('x_x_span', 'x_span'),
        result.replace('x_x_x_x_OWA', 'x_x_x_x_other'),
        result.replace(PF_URL, 'https://example.org/other.gif'),
    ])
        ok(!sameHtml(change, expected));
    for (const other of [
        body,
        image + expected,
        '<a href="#x_x_obrázek_x0020_1">link</a>' + expected,
        '<style>.x_spanWithBackgroundColor{color:red}</style>' + expected,
    ])
        ok(!sameHtml(saved(other), other));
});

void test('a Slovak Word image accepts one Outlook prefix only on an otherwise matching PF copy', () => {
    const id = 'x_x_x_Obrázok_x0020_112233';
    const body =
        '<img src="data:image/png;base64,AAAA" id="' +
        id +
        '">' +
        '<a href="mailto:a@example.test" title="mailto:a@example.test">a@example.test</a>';
    const expected = body + PF_HTML.replace(PF_URL, sk);
    const saved = (html: string) =>
        '<div>' +
        html.replace(id, 'x_' + id).replace('<div data-hagemann-pf="2027">', '<div>') +
        '</div>';
    const actual = saved(expected);
    ok(sameHtml(actual, expected));
    for (const change of [
        actual.replace('AAAA', 'BBBB'),
        actual.replace(sk, PF_URL),
        actual.replace('href="mailto:a', 'href="mailto:b'),
        actual.replace('title="mailto:a', 'title="mailto:b'),
        actual.replace(id, 'x_' + id),
        actual.replace('112233', '112234'),
    ])
        ok(!sameHtml(change, expected));
    ok(!sameHtml(saved(body), body));
    const referenced = expected + '<a href="#' + id + '">logo</a>';
    ok(!sameHtml(saved(referenced), referenced));
});

void test('OWS can remove only the extra space after a fixed Email gap on a PF copy', () => {
    const label = '<span style="color:black">Email:&nbsp;&nbsp; </span>';
    const link = '<span><u><a href="mailto:a@example.test">a@example.test</a></u></span>';
    const original = label + link;
    const saved = (value: string) =>
        '<div>' +
        value.replace(' </span>', '</span>').replace(' data-hagemann-pf="2027"', '') +
        '</div>';
    const planned = original + PF_HTML;
    const actual = saved(planned);
    ok(sameHtml(actual, planned));
    ok(!sameHtml(saved(original), original));
    for (const change of [
        actual.replace('&nbsp;', ''),
        actual.replace('mailto:a', 'mailto:b'),
        actual.replace('>a@', '>b@'),
        actual.replace('pf.gif', 'other.gif'),
    ]) {
        ok(!sameHtml(change, planned));
    }
    for (const other of [
        planned.replace('Email:', 'Name:'),
        planned.replace('mailto:', 'https:'),
        planned.replace('color:black', 'white-space:pre'),
        original + planned,
    ]) {
        ok(!sameHtml(saved(other).replace(' </span>', '</span>'), other));
    }
});

void test('OWS prefixes the auto-link class on OM without changing link identity or content', () => {
    const link = '<a href="mailto:test@example.org" id="a" class="OWAAutoLink">Test</a>';
    const stored = '<div>' + link.replace('OWAAutoLink', 'x_OWAAutoLink') + '</div>';
    ok(sameHtml(stored, link));
    for (const [from, to] of [
        ['test@', 'other@'],
        ['id="a"', 'id="b"'],
        ['Test', 'Other'],
        ['x_OWAAutoLink', 'x_other'],
    ]) {
        ok(!sameHtml(stored.replace(from, to), link));
    }
    ok(!sameHtml(stored.replace('x_', ''), link.replace('OWA', 'x_OWA')));
});

void test('OM retains full HTML, original RTF and inactive PF26. Only one HTML/TXT copy is published', async () => {
    const { request, data, writes } = fixture();
    const saved = await prepareGroupCopies(PILOT_EMAIL, 'mock', original, request, guard);
    deepStrictEqual(saved.signatures.slice(0, 2), original.signatures);
    deepStrictEqual(saved.signatures[2], {
        name: 'OM PF 2027',
        html: original.signatures[0].html.replace('</body>', PF_HTML + '</body>'),
        text: original.signatures[0].text,
    });
    deepStrictEqual(saved, data);
    strictEqual(saved.newMessage, 'OM');
    strictEqual(saved.replyAndForward, 'OM');
    deepStrictEqual(await prepareGroupCopies(PILOT_EMAIL, 'mock', original, request, guard), saved);
    deepStrictEqual(groupPlan(saved), groupPlan(original));
    const change = (activate: boolean) =>
        switchGroupDefaults(PILOT_EMAIL, 'mock', original, saved, activate, request, guard);
    deepStrictEqual(await change(true), groupPlan(original));
    deepStrictEqual(await change(true), data);
    deepStrictEqual(await change(false), saved);
    deepStrictEqual(await change(false), saved);
    strictEqual(writes.length, 3);
});

void test('two Slovak copies survive lost blob response and explicit list appends. Restore only unfinished choice', async () => {
    const email = 'tester@hagemann.sk';
    const { request, writes, options, data } = fixture(two, false, email);
    let checks = 0;
    const before = () => {
        checks++;
    };
    const prepare = () => prepareGroupCopies(email, 'mock', two, request, before, 'sk');
    options.lose = 1;
    await rejects(prepare(), { message: 'copy-network' });
    const saved = await prepare();
    strictEqual(writes.length, 4);
    strictEqual(saved.signatures.length, 5);
    for (const copy of saved.signatures.slice(3)) {
        strictEqual(copy.html.split(sk).length, 2);
        ok(!copy.html.includes(PF_URL));
    }
    const change = (active: boolean) =>
        switchGroupDefaults(email, 'mock', two, saved, active, request, before, 'sk');
    options.lose = 5;
    await rejects(change(true), { message: 'activate-network' });
    deepStrictEqual(await change(true), groupPlan(two, 'sk'));
    data.newMessage = original.newMessage;
    // An unsolicited edit during a confirmed campaign is a conflict. Only a
    // previous uncertain PATCH permits completing the same partial state.
    await rejects(
        switchGroupDefaults(email, 'mock', two, saved, false, request, before, 'sk', true),
        conflict,
    );
    deepStrictEqual(await change(false), saved);
    deepStrictEqual(
        writes[5].map((r) => [r.name, r.value]),
        [[reply, short.name]],
    );
    strictEqual(checks, writes.length);
});

void test('disabled choices remain disabled in both directions. A stale guard stops every PATCH', async () => {
    for (const key of ['newMessage', 'replyAndForward']) {
        const source = { ...two, [key]: '' };
        const { request, writes } = fixture(source);
        const stop = () => {
            throw new Error('stale');
        };
        await rejects(prepareGroupCopies(PILOT_EMAIL, 'mock', source, request, stop), /stale/);
        strictEqual(writes.length, 0);
        const saved = await prepareGroupCopies(PILOT_EMAIL, 'mock', source, request, guard);
        strictEqual(saved.signatures.length, 4);
        await rejects(
            switchGroupDefaults(PILOT_EMAIL, 'mock', source, saved, true, request, stop),
            /stale/,
        );
        const active = await switchGroupDefaults(
            PILOT_EMAIL,
            'mock',
            source,
            saved,
            true,
            request,
            guard,
        );
        deepStrictEqual(active, groupPlan(source));
        deepStrictEqual(
            await switchGroupDefaults(PILOT_EMAIL, 'mock', source, saved, false, request, guard),
            saved,
        );
        const changed = key === 'newMessage' ? reply : mail;
        deepStrictEqual(
            writes.slice(1).map((rows) => rows.map((r) => r.name)),
            [[changed], [changed]],
        );
    }
});

void test('manual edits, a conflicting hidden copy, changed defaults or ignored writes stop transition', async () => {
    const { request, writes, data, options, hidden } = fixture();
    const prepare = () => prepareGroupCopies(PILOT_EMAIL, 'mock', original, request, guard);
    hidden.set('OM PF 2027', [{ scope: PILOT_EMAIL, name: 'OM PF 2027' }]);
    await rejects(prepare(), conflict);
    hidden.clear();
    data.signatures[0].rtf += '!';
    await rejects(prepare(), conflict);
    strictEqual(writes.length, 0);
    data.signatures[0] = { ...original.signatures[0] };
    const saved = await prepare();
    const change = (activate: boolean) =>
        switchGroupDefaults(PILOT_EMAIL, 'mock', original, saved, activate, request, guard);
    options.ignore = true;
    await rejects(change(true), conflict);
    options.ignore = false;
    await change(true);
    data.replyAndForward = 'PF26';
    await rejects(change(false), conflict);
    data.replyAndForward = 'OM PF 2027';
    data.signatures[2].html += '!';
    await rejects(change(false), conflict);
    strictEqual(writes.length, 3);
});

void test('invalid sources, ambiguous plans, unusable names and disallowed accounts fail closed', async () => {
    throws(() => groupPlan({ ...original, newMessage: '', replyAndForward: '' }), {
        message: 'no-defaults',
    });
    throws(() => groupPlan({ ...original, newMessage: 'PF26' }), { message: 'existing-pf' });
    for (const html of [PF_HTML, '<img src="' + sk + '">', '<img src="' + PF_URL + '">']) {
        throws(
            () => groupPlan({ ...original, signatures: [{ ...original.signatures[0], html }] }),
            { message: 'existing-pf' },
        );
    }
    for (const html of ['<html><body>test', '<script>x()</script>', '<img onerror="x()">']) {
        throws(
            () => groupPlan({ ...original, signatures: [{ ...original.signatures[0], html }] }),
            { message: 'format' },
        );
    }
    const full = [
        ...original.signatures,
        ...Array.from({ length: 8 }, (_, i) => ({ ...short, name: 'S' + i })),
    ];
    throws(() => groupPlan({ ...original, signatures: full }), { message: 'copy-size' });
    throws(
        () =>
            groupPlan({
                ...original,
                signatures: [...original.signatures, { ...short, name: 'om pf 2027' }],
            }),
        conflict,
    );
    const { request } = fixture();
    for (const email of [LUCIE_EMAIL, FORMS_EMAIL, '../pilot@hagemann.cz', 'tester@external.org']) {
        await rejects(prepareGroupCopies(email, 'mock', original, request, guard), {
            message: 'scope',
        });
    }
});
