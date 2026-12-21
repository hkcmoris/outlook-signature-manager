import { deepStrictEqual, ok, rejects, strictEqual, throws } from 'node:assert/strict';
import { test } from 'node:test';
import { LUCIE_EMAIL, PF_HTML } from '@outlook-signature-manager/shared';
import { pfCopy, PfWriteError, saveCopy, switchDefaults } from '../src/roaming/pfWriter.js';
import type { RoamingData } from '../src/roaming/ows.js';

const original: RoamingData = {
    newMessage: 'MTZ podpis',
    replyAndForward: 'MTZ podpis',
    signatures: ['A', 'MTZ podpis', 'Č'].map((name) => ({
        name,
        html: `<div><a href="mailto:test@example.org">${name}</a><img src="data:image/png;base64,AAAA"></div>\r\n`,
        text: name + '\r\n',
    })),
};
const copy = 'MTZ podpis PF 2027';
const list = 'roaming_signature_list';
const fresh = 'roaming_new_signature';
const reply = 'roaming_reply_signature';
const scope = LUCIE_EMAIL;
const root = `https://outlook.office.com/ows/${scope}/v1/OutlookCloudSettings/settings`;
const settings = [list, fresh, reply].join(',');
const conflict = { message: 'conflict' };

function fixture(autoAdd = true) {
    const data = structuredClone(original);
    type Row = Record<string, string>;
    const writes: Row[][] = [];
    const options = {
        hidden: [] as Row[],
        defaultType: 'String',
        code: 200,
        corruptCopy: false,
        ignoreDefaults: false,
    };
    const request: typeof fetch = (url, init) => {
        const headers = new Headers(init?.headers);
        strictEqual(headers.get('Authorization'), 'Bearer mock');
        strictEqual(init?.credentials, 'omit');
        strictEqual(init?.redirect, 'error');
        strictEqual(init?.cache, 'no-store');
        ok(init?.signal);
        if (init.method === 'GET') {
            ok(typeof url === 'string' && url.startsWith(root + '?settingname='));
            const name = new URL(url).searchParams.get('settingname');
            if (name === settings)
                return Promise.resolve(
                    Response.json([
                        {
                            name: fresh,
                            scope,
                            value: data.newMessage,
                            secondaryKey: 'Roaming_New_Signature',
                            type: options.defaultType,
                        },
                        {
                            name: reply,
                            scope,
                            value: data.replyAndForward,
                            type: options.defaultType,
                        },
                        {
                            name: list,
                            scope,
                            secondaryKey: list,
                            value: data.signatures.map((s) => s.name).join(','),
                            type: 'BlobArray',
                        },
                    ]),
                );
            const signature = data.signatures.find((s) => s.name === name);
            return Promise.resolve(
                Response.json(
                    signature
                        ? [
                              {
                                  name,
                                  scope,
                                  parentSetting: list,
                                  secondaryKey: 'htm',
                                  value: signature.html,
                              },
                              {
                                  name,
                                  scope,
                                  parentSetting: list,
                                  secondaryKey: 'txt',
                                  value: signature.text,
                              },
                          ]
                        : options.hidden,
                ),
            );
        }
        strictEqual(url, root + '/account');
        strictEqual(init.method, 'PATCH');
        strictEqual(headers.get('Content-Type'), 'application/json');
        ok(typeof init.body === 'string');
        const rows = JSON.parse(init.body) as Row[];
        writes.push(rows);
        if (options.code !== 200)
            return Promise.resolve(new Response('secret', { status: options.code }));
        if (rows[0].name === copy) {
            strictEqual(headers.get('x-islargesetting'), 'true');
            options.hidden = rows;
            if (options.corruptCopy) options.hidden[0].value += 'ad';
        }
        if ((autoAdd && rows[0].name === copy) || rows[0].name === list) {
            data.signatures.push({
                name: copy,
                html: options.hidden[0].value,
                text: options.hidden[1].value,
            });
        }
        if (!options.ignoreDefaults)
            for (const row of rows) {
                if (row.name === fresh) data.newMessage = row.value;
                if (row.name === reply) data.replyAndForward = row.value;
            }
        return Promise.resolve(new Response(null, { status: 204 }));
    };
    return { options, request, writes, data };
}

void test('writes only a new HTML and text pair, verifies readback and restores both choices without deleting it', async () => {
    const { writes, request, data } = fixture();
    const saved = await saveCopy('mock', original, request);
    deepStrictEqual(saved.signatures.slice(0, 3), original.signatures);
    deepStrictEqual(saved.signatures[3], {
        name: copy,
        html: original.signatures[1].html + PF_HTML,
        text: original.signatures[1].text,
    });
    deepStrictEqual(
        writes[0].map((r) => [
            r.scope,
            r.name,
            r.parentSetting,
            r.secondaryKey,
            r.value,
            r['value@is.Large'],
        ]),
        [
            [scope, copy, list, 'htm', saved.signatures[3].html, true],
            [scope, copy, list, 'txt', saved.signatures[3].text, true],
        ],
    );
    const active = await switchDefaults('mock', saved, true, request);
    deepStrictEqual(active, { ...saved, newMessage: copy, replyAndForward: copy });
    deepStrictEqual(await switchDefaults('mock', active, false, request), saved);
    deepStrictEqual(data, saved);
    strictEqual(writes.length, 3);
    for (const [i, value] of [copy, original.newMessage].entries()) {
        const common = { scope, type: 'String', value, itemClass: 'RoamingSetting' };
        deepStrictEqual(writes[i + 1], [
            { ...common, name: fresh, secondaryKey: 'Roaming_New_Signature' },
            { ...common, name: reply },
        ]);
    }
});

void test('explicit append only after confirming the exact hidden blob and unchanged list', async () => {
    const { request, writes } = fixture(false);
    deepStrictEqual(await saveCopy('mock', original, request), pfCopy(original));
    deepStrictEqual(writes[1], [
        {
            name: list,
            scope,
            type: 'BlobArray',
            secondaryKey: list,
            itemClass: 'RoamingSetting',
            value: 'A,MTZ podpis,Č,' + copy,
        },
    ]);
    for (const auto of [true, false]) {
        const attempt = fixture(auto);
        attempt.options.corruptCopy = true;
        await rejects(saveCopy('mock', original, attempt.request), conflict);
        strictEqual(attempt.writes.length, 1);
    }
});

void test('fails closed on existing PF, RTF, different defaults, hidden copy, metadata mismatch or stale data', async () => {
    const source = original.signatures[1];
    for (const override of [
        { rtf: 'rtf' },
        { html: source.html + PF_HTML },
        { html: '<script>bad()</script>' },
        { name: 'other' },
    ]) {
        const data = structuredClone(original);
        data.signatures[1] = { ...source, ...override };
        throws(() => pfCopy(data), PfWriteError);
    }
    throws(() => pfCopy(pfCopy(original)), PfWriteError);
    throws(() => pfCopy({ ...original, newMessage: 'A' }), PfWriteError);
    const { data, options, request, writes } = fixture();
    options.defaultType = 'not allowed';
    await rejects(saveCopy('mock', original, request), { message: 'default-type' });
    options.defaultType = 'String';
    options.hidden = [{ scope, name: copy }];
    await rejects(saveCopy('mock', original, request), conflict);
    options.hidden = [];
    data.signatures[2].text += 'changed';
    await rejects(saveCopy('mock', original, request), conflict);
    strictEqual(writes.length, 0);
});

void test('restores a partial change only, rejects unexpected choices, checks activation readback', async () => {
    const { data, request, writes, options } = fixture();
    const saved = await saveCopy('mock', original, request);
    options.ignoreDefaults = true;
    await rejects(switchDefaults('mock', saved, true, request), conflict);
    options.ignoreDefaults = false;
    data.replyAndForward = copy;
    await rejects(switchDefaults('mock', saved, true, request), conflict);
    deepStrictEqual(await switchDefaults('mock', structuredClone(data), false, request), saved);
    deepStrictEqual(
        writes[2].map((r) => r.name),
        [reply],
    );
    data.replyAndForward = 'A';
    await rejects(switchDefaults('mock', structuredClone(data), false, request), conflict);
    strictEqual(writes.length, 3);
});

void test('resumes Outlook-formatted copy without rewriting it or accepting a different logo, link, text or PF', async () => {
    const { request, data, writes } = fixture();
    const saved = await saveCopy('mock', original, request);
    const wrapped =
        '<div>\r\n' + saved.signatures[3].html.replace(' data-hagemann-pf="2027"', '') + '</div>';
    data.signatures[3].html = wrapped;
    data.signatures.unshift(data.signatures.pop()!);
    const freshCopy = await saveCopy('mock', structuredClone(data), request);
    strictEqual(writes.length, 1);
    const running = await switchDefaults('mock', freshCopy, true, request);
    await switchDefaults('mock', running, false, request);
    for (const token of ['test@example.org', 'AAAA', 'MTZ podpis', '/pf/pf.gif', '600']) {
        data.signatures[0].html = wrapped.replace(token, 'different');
        await rejects(saveCopy('mock', structuredClone(data), request), conflict);
    }
    strictEqual(writes.length, 3);
});

void test('never returns raw response bodies, token or upstream errors', async () => {
    const { request, options, writes } = fixture();
    options.code = 403;
    await rejects(saveCopy('mock', original, request), { message: 'copy-403' });
    strictEqual(writes.length, 1);
    await rejects(
        saveCopy('secret', original, () => Promise.reject(new Error('secret'))),
        { message: 'read' },
    );
});
