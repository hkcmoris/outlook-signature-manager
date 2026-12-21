import { deepStrictEqual, ok, strictEqual } from 'node:assert/strict';
import { PILOT_EMAIL } from '@outlook-signature-manager/shared';
import type { RoamingData } from '../src/roaming/ows.js';

export const original: RoamingData = {
    newMessage: 'OM',
    replyAndForward: 'OM',
    signatures: [
        {
            name: 'OM',
            html: '<html><head><style>p{color:navy}</style></head><body lang="cs"><p>Test<img src="data:image/png;base64,AAAA"></p></body></html>\r\n',
            text: 'Test\r\n',
            rtf: '{\\rtf1 Test}',
        },
        { name: 'PF26', html: '<img src="https://example.org/old.gif">', text: 'PF26' },
    ],
};
export const short = {
    name: 'Krátký',
    html: '<a href="mailto:test@example.org">Test</a>',
    text: 'Test',
};
export const two = {
    ...original,
    replyAndForward: short.name,
    signatures: [...original.signatures, short],
};
const names = 'roaming_signature_list';
export const mail = 'roaming_new_signature';
export const reply = 'roaming_reply_signature';
const index = [names, mail, reply].join(',');

type Row = Record<string, string>;

export function fixture(initial = original, autoList = true, scope = PILOT_EMAIL as string) {
    const root = 'https://outlook.office.com/ows/' + scope + '/v1/OutlookCloudSettings/settings';
    const data = structuredClone(initial);
    const hidden = new Map<string, Row[]>();
    const writes: Row[][] = [];
    const options = { lose: 0, ignore: false };
    const request: typeof fetch = (url, init) => {
        ok(typeof url === 'string' && url.startsWith(root));
        strictEqual(init?.credentials, 'omit');
        strictEqual(init?.redirect, 'error');
        strictEqual(init?.cache, 'no-store');
        const headers = new Headers(init.headers);
        strictEqual(headers.get('Authorization'), 'Bearer mock');
        if (init.method === 'GET') {
            const name = new URL(url).searchParams.get('settingname');
            ok(name);
            if (name === index)
                return Promise.resolve(
                    Response.json([
                        {
                            scope,
                            name: names,
                            type: 'BlobArray',
                            value: data.signatures.map((s) => s.name).join(','),
                        },
                        { scope, name: mail, type: 'String', value: data.newMessage },
                        { scope, name: reply, type: 'Blob', value: data.replyAndForward },
                    ]),
                );
            const signature = data.signatures.find((s) => s.name === name);
            if (!signature) return Promise.resolve(Response.json(hidden.get(name) ?? []));
            const row = { scope, name, parentSetting: names };
            return Promise.resolve(
                Response.json([
                    { ...row, secondaryKey: 'htm', value: signature.html },
                    { ...row, secondaryKey: 'txt', value: signature.text },
                    ...(signature.rtf
                        ? [{ ...row, secondaryKey: 'rtf', value: signature.rtf }]
                        : []),
                ]),
            );
        }
        strictEqual(url, root + '/account');
        strictEqual(init.method, 'PATCH');
        ok(typeof init.body === 'string');
        const rows = JSON.parse(init.body) as Row[];
        writes.push(rows);
        ok(rows.every((r) => r.scope === scope));
        function add(name: string) {
            const values = hidden.get(name);
            ok(values);
            data.signatures.push({ name, html: values[0].value, text: values[1].value });
            hidden.delete(name);
        }
        const first = rows[0];
        if (first.parentSetting === names) {
            strictEqual(headers.get('x-islargesetting'), 'true');
            deepStrictEqual(
                rows.map((r) => r.secondaryKey),
                ['htm', 'txt'],
            );
            hidden.set(first.name, rows);
            if (autoList) add(first.name);
        } else if (first.name === names) {
            add(first.value.split(',').at(-1)!);
            strictEqual(first.value, data.signatures.map((s) => s.name).join(','));
        } else if (!options.ignore) {
            for (const row of rows) {
                if (row.name === mail) data.newMessage = row.value;
                if (row.name === reply) data.replyAndForward = row.value;
            }
        }
        if (options.lose === writes.length) throw new Error('private response');
        return Promise.resolve(new Response(null, { status: 204 }));
    };
    return { data, hidden, writes, options, request };
}
