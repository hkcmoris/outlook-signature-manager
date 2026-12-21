import { isDeepStrictEqual } from 'node:util';
import { LUCIE_EMAIL, PF_HTML } from '@outlook-signature-manager/shared';
import { readMember, type RoamingData } from './ows.js';

// Experimental, single-mailbox pilot. No caller-supplied mailbox, setting name or HTML.
const personal = 'MTZ podpis';
const campaign = 'MTZ podpis PF 2027';
const list = 'roaming_signature_list';
const fresh = 'roaming_new_signature';
const reply = 'roaming_reply_signature';
const index = [list, fresh, reply];
type Signature = RoamingData['signatures'][number];

export class PfWriteError extends Error {}

function check(valid: unknown, code = 'conflict'): asserts valid {
    if (!valid) throw new PfWriteError(code);
}

export function pfCopy(original: RoamingData): RoamingData {
    const source = original.signatures.find(({ name }) => name === personal);
    check(
        source &&
            source.html.trim() &&
            source.text.trim() &&
            original.newMessage === personal &&
            original.replyAndForward === personal &&
            original.signatures.length === 3 &&
            new Set(original.signatures.map(({ name }) => name.normalize('NFKC').toLowerCase()))
                .size === 3 &&
            original.signatures.every(
                ({ name, html, text, rtf }) =>
                    name.normalize('NFKC').toLowerCase() !== campaign.toLowerCase() &&
                    rtf === undefined &&
                    !/data-hagemann-pf|\/pf\/pf\.gif|PF HAGEMANN 2027/i.test(html + text),
            ) &&
            !/<\/?(?:html|body|script|iframe|object|embed|form|base|svg)\b|\bon\w+\s*=|javascript:/i.test(
                source.html,
            ),
    );
    const copy = { name: campaign, html: source.html + PF_HTML, text: source.text };
    check(Buffer.byteLength(JSON.stringify(copy)) < 1024 * 1024, 'copy-size');
    return { ...original, signatures: [...original.signatures, copy] };
}

// Outlook wraps the new fragment, reformats CSS and drops its private tracking
// attributes. Use this narrow equivalence only for the derived copy. Originals,
// names, text, defaults and the actual post-write snapshot stay byte-exact.
function comparable(html: string): string {
    return html
        .replace(/\r?\n/g, '')
        .replace(
            / style="([^"]*)"/g,
            (_, css: string) =>
                ' style="' +
                css.replace(/:\s+/g, ':').replace(/,\s+/g, ',').replace(/;$/, '') +
                '"',
        )
        .replace(/<a [^>]+>/gi, (tag) =>
            tag
                .replace(/ class="x_x_OWAAutoLink"/g, ' class="x_OWAAutoLink"')
                .replace(/ data-(?:linkindex|auth)="[^"]*"/g, ''),
        )
        .replace(/<img [^>]+>/gi, (tag) => tag.replace(/ data-(?:imagetype|custom)="[^"]*"/g, ''));
}

export function sameHtml(actual: string, expected: string): boolean {
    if (actual === expected) return true;
    const wrapped = '<div>' + expected.replace('<div data-hagemann-pf="2027">', '<div>') + '</div>';
    const stored = comparable(actual);
    const planned = comparable(wrapped);
    if (stored === planned) return true;
    // On a PF copy Outlook can drop a single trailing ASCII space after
    // the two fixed spaces separating the Email label from its mailto link.
    const emailGap =
        /(<span(?: [^>]*)?>Email:&nbsp;&nbsp;) (?=<\/span><span(?: [^>]*)?><u><a(?: [^>]*)? href="mailto:)/;
    if (
        expected.includes('<div data-hagemann-pf="2027">') &&
        !/<(?:pre|style|link|textarea)\b|white-space\s*:/i.test(planned) &&
        stored === planned.replace(emailGap, '$1')
    )
        return true;
    // OWS can add one x_ to its Signature container. Never rename an arbitrary
    // id, a fragment target, a duplicate or anything in the archived original.
    const container = /<div id="((?:x_)+Signature)"(?=[ >])/;
    const id = container.exec(planned)?.[1];
    if (
        id &&
        planned.indexOf(id) === planned.lastIndexOf(id) &&
        !planned.includes('x_' + id) &&
        !planned.includes('#' + id) &&
        stored === planned.replace(container, '<div id="x_$1"')
    )
        return true;
    // OWS can add one x_ to a Word image ID and the associated Outlook
    // classes on the same save. Predict that exact change on a PF copy only.
    const imageId = /<img [^>]*? id="((?:x_)+(?:obr\u00e1zek|Obr\u00e1zok)_x0020_[1-9]\d*)"/.exec(
        planned,
    )?.[1];
    if (
        imageId &&
        expected.includes('<div data-hagemann-pf="2027">') &&
        !/<(?:style|link)\b/i.test(planned) &&
        planned.indexOf(imageId) === planned.lastIndexOf(imageId)
    ) {
        const prefixed = planned
            .replace(' id="' + imageId + '"', ' id="x_' + imageId + '"')
            .replace(/<span [^>]+>/g, (tag) =>
                tag.replace(/ class="((?:x_)+spanWithBackgroundColor)"/, ' class="x_$1"'),
            )
            .replace(/<a [^>]+>/g, (tag) =>
                tag.replace(/ class="((?:x_)+OWAAutoLink)"/, ' class="x_$1"'),
            );
        if (stored === prefixed) return true;
    }
    // OWS also prefixes unprefixed auto-links on the first round trip. Only
    // allow that direction, on anchors, keeping href, id and text intact.
    return (
        stored ===
        planned.replace(/<a [^>]+>/gi, (tag) =>
            tag.replace(' class="OWAAutoLink"', ' class="x_OWAAutoLink"'),
        )
    );
}

function verifyCopy(actual: RoamingData, expected: RoamingData): void {
    // Outlook may insert the new name before the existing three.
    const rest = actual.signatures.filter(({ name }) => name !== campaign);
    const copy = actual.signatures.find(({ name }) => name === campaign);
    check(
        actual.signatures.length === 4 &&
            copy &&
            sameHtml(copy.html, expected.signatures[3].html) &&
            isDeepStrictEqual(
                {
                    ...actual,
                    signatures: [...rest, { ...copy, html: expected.signatures[3].html }],
                },
                expected,
            ),
    );
}

export function transport(token: string, request: typeof fetch, email: string) {
    check(/^(?=.{1,64}@)[a-z0-9_'-]+(?:\.[a-z0-9_'-]+)*@hagemann\.(?:cz|sk)$/.test(email), 'scope');
    const endpoint = `https://outlook.office.com/ows/${email}/v1/OutlookCloudSettings/settings`;
    check(token && !/\s/.test(token), 'token');
    async function send(stage: string, large: boolean, body?: unknown[], signature?: string) {
        const query = signature ? encodeURIComponent(signature) : index.join(',');
        try {
            const response = await request(
                endpoint + (body ? '/account' : '?settingname=' + query),
                {
                    method: body ? 'PATCH' : 'GET',
                    headers: {
                        Authorization: `Bearer ${token}`,
                        'x-islargesetting': String(large),
                        ...(body && { 'Content-Type': 'application/json' }),
                    },
                    body: body && JSON.stringify(body),
                    cache: 'no-store',
                    redirect: 'error',
                    credentials: 'omit',
                    signal: AbortSignal.timeout(10_000),
                },
            );
            if (response.redirected || !response.ok || (!body && response.status !== 200)) {
                await response.body?.cancel();
                throw new PfWriteError(`${stage}-${response.status}`);
            }
            return response;
        } catch (error) {
            if (error instanceof PfWriteError) throw error;
            throw new PfWriteError(stage + '-network');
        }
    }

    async function rows(signature?: string) {
        const large = !!signature;
        const response = await send(large ? 'probe' : 'index', large, undefined, signature);
        const max = large ? 2 * 1024 * 1024 : 16 * 1024;
        try {
            check(response.body);
            const chunks: Uint8Array[] = [];
            let size = 0;
            for await (const chunk of response.body) {
                size += chunk.length;
                check(size <= max);
                chunks.push(chunk);
            }
            const result: unknown = JSON.parse(
                new TextDecoder('utf-8', { fatal: true }).decode(Buffer.concat(chunks)),
            );
            check(Array.isArray(result) && result.length <= 3);
            return (result as unknown[]).map((value) => {
                check(value && typeof value === 'object' && !Array.isArray(value));
                const row = value as Record<string, unknown>;
                check(typeof row.scope === 'string' && row.scope.toLowerCase() === email);
                return row;
            });
        } catch {
            throw new PfWriteError(large ? 'probe-data' : 'index-data');
        }
    }

    async function settings(expected: RoamingData) {
        const values = [
            expected.signatures.map((s) => s.name).join(','),
            expected.newMessage,
            expected.replyAndForward,
        ];
        const result = await rows();
        check(result.length === 3);
        return index.map((key, i) => {
            const row = result.find(
                (r) => typeof r.name === 'string' && r.name.toLowerCase() === key,
            );
            check(row && row.value === values[i]);
            const { name, secondaryKey, type, itemClass, parentSetting } = row;
            check(itemClass == null || itemClass === 'RoamingSetting', 'index-class');
            check(parentSetting == null || parentSetting === '', 'index-parent');
            check(
                secondaryKey == null ||
                    secondaryKey === '' ||
                    (typeof secondaryKey === 'string' && secondaryKey.toLowerCase() === key),
                'index-key',
            );
            check(
                typeof type === 'string' &&
                    (key === list ? /^BlobArray$/i : /^(String|Blob)$/i).test(type),
                key === list ? 'list-type' : 'default-type',
            );
            return { name, secondaryKey, type, scope: email, itemClass: 'RoamingSetting' };
        });
    }

    return {
        settings,
        read: () =>
            readMember(email, token, request).catch(() => {
                throw new PfWriteError('read');
            }),
        async probe(copy: Signature) {
            const result = await rows(copy.name);
            if (!result.length) return false;
            check(result.length === 2);
            for (const [part, content] of [
                ['htm', copy.html],
                ['txt', copy.text],
            ]) {
                check(
                    result.some(
                        (r) =>
                            r.name === copy.name &&
                            r.parentSetting === list &&
                            r.secondaryKey === part &&
                            r.value === content,
                    ),
                );
            }
            return true;
        },
        async writeCopy(copy: Signature) {
            const timestamp = 621355968000000000 + Date.now() * 10000;
            await this.patch(
                'copy',
                ['htm', 'txt'].map((secondaryKey) => ({
                    itemClass: 'RoamingSetting',
                    scope: email,
                    name: copy.name,
                    parentSetting: list,
                    metadata: 'encoding:utf-8',
                    secondaryKey,
                    type: 'Blob',
                    timestamp,
                    value: secondaryKey === 'htm' ? copy.html : copy.text,
                    'value@is.Large': true,
                })),
            );
        },
        async patch(stage: 'copy' | 'list' | 'activate' | 'restore', body: unknown[]) {
            const response = await send(stage, stage === 'copy', body);
            await response.body?.cancel().catch(() => undefined);
        },
    };
}

export async function saveCopy(
    token: string,
    original: RoamingData,
    request: typeof fetch = fetch,
): Promise<RoamingData> {
    const target = pfCopy({
        ...original,
        signatures: original.signatures.filter((s) => s.name !== campaign),
    });
    const copy = target.signatures[3];
    const api = transport(token, request, LUCIE_EMAIL);
    check(isDeepStrictEqual(await api.read(), original));
    await api.settings(original);
    if (original.signatures.length === 4) {
        verifyCopy(original, target);
        return original; // A verified, previously saved trial copy is never rewritten.
    }
    check(!(await api.probe(copy))); // Do not replace a hidden or unlisted copy.
    await api.writeCopy(copy);
    let actual = await api.read();
    if (isDeepStrictEqual(actual, original)) {
        // Only append to an unchanged list if Outlook actually stored the exact new blob.
        check(await api.probe(copy));
        const [names] = await api.settings(original);
        await api.patch('list', [
            { ...names, value: target.signatures.map((s) => s.name).join(',') },
        ]);
        actual = await api.read();
    }
    verifyCopy(actual, target);
    return actual;
}

export function verifySavedCopy(expected: RoamingData): void {
    const canonical = pfCopy({
        newMessage: personal,
        replyAndForward: personal,
        signatures: expected.signatures.filter(({ name }) => name !== campaign),
    });
    verifyCopy({ ...expected, newMessage: personal, replyAndForward: personal }, canonical);
}

export async function switchDefaults(
    token: string,
    expected: RoamingData,
    activate: boolean,
    request: typeof fetch = fetch,
    beforePatch?: () => void,
): Promise<RoamingData> {
    verifySavedCopy(expected);
    const current = [expected.newMessage, expected.replyAndForward];
    check(current.every((name) => name === personal || (!activate && name === campaign)));
    const api = transport(token, request, LUCIE_EMAIL);
    check(isDeepStrictEqual(await api.read(), expected));
    const [, mail, replies] = await api.settings(expected);
    const value = activate ? campaign : personal;
    // On partial activation, rollback only the default which actually changed.
    const changes = [mail, replies]
        .filter((_, i) => current[i] !== value)
        .map((row) => ({ ...row, value }));
    if (changes.length) {
        beforePatch?.();
        await api.patch(activate ? 'activate' : 'restore', changes);
    }
    const actual = await api.read();
    check(isDeepStrictEqual(actual, { ...expected, newMessage: value, replyAndForward: value }));
    return actual;
}
