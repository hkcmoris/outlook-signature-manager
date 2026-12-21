import { isDeepStrictEqual } from 'node:util';
import {
    FORMS_EMAIL,
    LUCIE_EMAIL,
    PF_HTML,
    PF_SK_URL,
    PF_URL,
} from '@outlook-signature-manager/shared';
import type { RoamingData } from './ows.js';
import { PfWriteError, sameHtml, transport } from './pfWriter.js';

type Signature = RoamingData['signatures'][number];
type Variant = 'cz' | 'sk';
const choices = ['newMessage', 'replyAndForward'] as const;
const mib = 1024 * 1024;
const existingPf = /data-hagemann-pf|\/pf\/(?:pf|sk)\.gif|\bpf(?:\s+hagemann)?\s*(?:20)?\d{2}\b/i;
const unsafeHtml = /<\/?(?:script|iframe|object|embed|form|base|svg)\b|\bon\w+\s*=|javascript:/i;

function check(valid: unknown, code = 'conflict'): asserts valid {
    if (!valid) throw new PfWriteError(code);
}

function withPf(html: string, variant: Variant): string {
    check(!unsafeHtml.test(html), 'format');
    const block = variant === 'sk' ? PF_HTML.replace(PF_URL, PF_SK_URL) : PF_HTML;
    if (!/<\/?(?:html|body)\b/i.test(html)) return html + block;

    // Keep Outlook/Word document headers and inline images byte-for-byte. Never append
    // outside a document or guess the insertion point in a malformed body.
    const end = /<\/body\s*>\s*(?:<\/html\s*>\s*)?$/i.exec(html);
    check(
        end && html.match(/<body\b/gi)?.length === 1 && html.match(/<\/body\b/gi)?.length === 1,
        'format',
    );
    return html.slice(0, end.index) + block + html.slice(end.index);
}

// A Word fragment on its first trip through Outlook can acquire HTML entities
// and CSS spacing. Predict that serialization only for the new PNG copy.
function outlookLogoHtml(html: string): string {
    return html.replace(/<[^>]*>|[^<]+/g, (part) => {
        if (part.startsWith('<'))
            return part.replace(/ style="[^"]*"/g, (style) =>
                style.replace(/;(?=[a-z-]+:)/g, '; '),
            );
        return part.replace(/\u00a0/g, '&nbsp;').replace(/([^\r\n])\r?\n(?=[^\r\n])/g, '$1 ');
    });
}

function matches(copy: Signature, expected: Signature): boolean {
    return (
        copy.name === expected.name &&
        copy.text === expected.text &&
        copy.rtf === undefined &&
        (sameHtml(copy.html, expected.html) ||
            (expected.name.endsWith(' PNG') && sameHtml(copy.html, outlookLogoHtml(expected.html))))
    );
}

const key = (name: string) => name.normalize('NFKC').toLowerCase();

function checkCopySize(copy: Signature) {
    check(copy.name.length <= 120 && Buffer.byteLength(JSON.stringify(copy)) < mib, 'copy-size');
}

function checkListSize(signatures: Signature[]) {
    // Leave room for the OWS envelopes under the reader's four MiB aggregate budget.
    check(
        signatures.length <= 10 && Buffer.byteLength(JSON.stringify(signatures)) < 3.75 * mib,
        'copy-size',
    );
}

export function groupPlan(original: RoamingData, variant: Variant = 'cz'): RoamingData {
    check(variant === 'cz' || variant === 'sk', 'format');
    check(original.newMessage || original.replyAndForward, 'no-defaults');
    const signatures = [...original.signatures];
    check(new Set(signatures.map((s) => key(s.name))).size === signatures.length);
    function derive(name: string) {
        if (!name) return '';
        const source = original.signatures.find((s) => s.name === name);
        check(source && source.html.trim() && source.text.trim(), 'format');
        check(![name, source.html, source.text].some((s) => existingPf.test(s)), 'existing-pf');
        const copy = {
            name: name + (variant === 'sk' ? ' PF 2027 SK' : ' PF 2027'),
            html: withPf(source.html, variant),
            text: source.text,
        };
        checkCopySize(copy);
        const existing = signatures.find((s) => key(s.name) === key(copy.name));
        if (existing) check(matches(existing, copy));
        else signatures.push(copy);
        return copy.name;
    }

    const newMessage = derive(original.newMessage);
    const replyAndForward = derive(original.replyAndForward);
    checkListSize(signatures);
    return { newMessage, replyAndForward, signatures };
}

// The worker pins the exact approved plan by digest. The writer also enforces
// the only permitted operation: append a single personal HTML/TXT copy.
function checkLogoPlan(original: RoamingData, plan: RoamingData) {
    const source = original.signatures.find((s) => s.name === original.newMessage);
    const copy = plan.signatures.at(-1);
    check(
        source &&
            source.name &&
            original.replyAndForward === source.name &&
            copy &&
            copy.name === source.name + ' PNG' &&
            plan.newMessage === copy.name &&
            plan.replyAndForward === copy.name &&
            isDeepStrictEqual(plan.signatures.slice(0, -1), original.signatures) &&
            new Set(plan.signatures.map((s) => key(s.name))).size === plan.signatures.length &&
            copy.rtf === undefined &&
            copy.text === source.text &&
            source.text.trim() &&
            typeof copy.html === 'string',
    );
    checkCopySize(copy);
    checkListSize(plan.signatures);
    const images = copy.html.match(/<img\b[^>]*>/gi);
    check(
        ![copy.name, copy.text, copy.html, source.html].some((s) => existingPf.test(s)) &&
            !unsafeHtml.test(copy.html) &&
            images?.length === 1 &&
            images[0].match(/\ssrc(?:set)?\s*=/gi)?.length === 1 &&
            /\ssrc="data:image\/png;base64,[a-z0-9+/]+={0,2}"/i.test(images[0]),
    );
}

function verifyPreparation(
    original: RoamingData,
    plan: RoamingData,
    actual: RoamingData,
    complete: boolean,
) {
    check(choices.every((key) => original[key] === actual[key]));
    const added = plan.signatures.slice(original.signatures.length);
    const originals = actual.signatures.filter((s) => !added.some((c) => c.name === s.name));
    check(isDeepStrictEqual(originals, original.signatures));
    for (const copy of added) {
        const found = actual.signatures.filter((s) => s.name === copy.name);
        if (complete || found.length) check(found.length === 1 && matches(found[0], copy));
    }
}

// Only the campaign worker, after binding the delegated token to the approved account,
// may call these writers. The two special pilots retain their independent lifecycles.
function groupApi(email: string, token: string, request: typeof fetch) {
    check(email !== FORMS_EMAIL && email !== LUCIE_EMAIL, 'scope');
    return transport(token, request, email);
}

// Recovery after an ambiguous readback must never issue another PATCH.
export async function verifyStoredCopies(
    email: string,
    token: string,
    original: RoamingData,
    actual: RoamingData,
    request: typeof fetch,
    variant: Variant,
): Promise<void> {
    const plan = groupPlan(original, variant);
    check(plan.signatures.length > original.signatures.length);
    verifyPreparation(original, plan, actual, true);
    await groupApi(email, token, request).settings(actual);
}

export async function verifyStoredLogoCopy(
    email: string,
    token: string,
    original: RoamingData,
    plan: RoamingData,
    actual: RoamingData,
    request: typeof fetch,
): Promise<void> {
    checkLogoPlan(original, plan);
    verifyPreparation(original, plan, actual, true);
    await groupApi(email, token, request).settings(actual);
}

export async function prepareGroupCopies(
    email: string,
    token: string,
    original: RoamingData,
    request: typeof fetch,
    guard: () => void,
    variant: Variant = 'cz',
): Promise<RoamingData> {
    const plan = groupPlan(original, variant);
    return prepareCopies(original, plan, groupApi(email, token, request), guard);
}

export async function prepareLogoCopy(
    email: string,
    token: string,
    original: RoamingData,
    plan: RoamingData,
    request: typeof fetch,
    guard: () => void,
): Promise<RoamingData> {
    checkLogoPlan(original, plan);
    return prepareCopies(original, plan, groupApi(email, token, request), guard);
}

async function prepareCopies(
    original: RoamingData,
    plan: RoamingData,
    api: ReturnType<typeof groupApi>,
    guard: () => void,
): Promise<RoamingData> {
    let current = await api.read();
    verifyPreparation(original, plan, current, false);
    for (const copy of plan.signatures.slice(original.signatures.length)) {
        const listed = () => current.signatures.some((s) => s.name === copy.name);
        if (listed()) continue;
        if (!(await api.probe(copy))) {
            await api.settings(current);
            guard();
            await api.writeCopy(copy);
            current = await api.read();
            verifyPreparation(original, plan, current, false);
        }
        if (!listed()) {
            // Some OWS stores need an explicit list update. Resume a lost response
            // only for an exact pair of blobs, never overwrite a namesake.
            check(await api.probe(copy));
            const [list] = await api.settings(current);
            const value = [...current.signatures.map((s) => s.name), copy.name].join(',');
            guard();
            await api.patch('list', [{ ...list, value }]);
            current = await api.read();
            verifyPreparation(original, plan, current, false);
            check(listed());
        }
    }
    verifyPreparation(original, plan, current, true);
    // Validate the default setting types before the worker requests any Exchange change.
    await api.settings(current);
    return current;
}

export async function switchGroupDefaults(
    email: string,
    token: string,
    original: RoamingData,
    prepared: RoamingData,
    activate: boolean,
    request: typeof fetch,
    guard: () => void,
    variant: Variant = 'cz',
    requireActive = false,
): Promise<RoamingData> {
    const plan = groupPlan(original, variant);
    return changeDefaults(
        original,
        plan,
        prepared,
        groupApi(email, token, request),
        guard,
        activate ? 'activate' : 'restore',
        !activate && !requireActive,
    );
}

export async function activateLogoCopy(
    email: string,
    token: string,
    original: RoamingData,
    plan: RoamingData,
    prepared: RoamingData,
    request: typeof fetch,
    guard: () => void,
): Promise<RoamingData> {
    checkLogoPlan(original, plan);
    return changeDefaults(
        original,
        plan,
        prepared,
        groupApi(email, token, request),
        guard,
        'activate',
        true,
    );
}

async function changeDefaults(
    original: RoamingData,
    plan: RoamingData,
    prepared: RoamingData,
    api: ReturnType<typeof groupApi>,
    guard: () => void,
    operation: 'activate' | 'restore',
    resume: boolean,
): Promise<RoamingData> {
    verifyPreparation(original, plan, prepared, true);
    const current = await api.read();
    check(isDeepStrictEqual(current.signatures, prepared.signatures));
    const [source, target] = operation === 'activate' ? [original, plan] : [plan, original];
    if (choices.every((key) => current[key] === target[key])) return current;
    // A resumed PATCH may complete one known choice, never overwrite a third one.
    check(
        choices.every(
            (key) => current[key] === source[key] || (resume && current[key] === target[key]),
        ),
    );
    const [, mail, replies] = await api.settings(current);
    const changes = choices.flatMap((key, index) =>
        current[key] === target[key]
            ? []
            : [{ ...(index === 0 ? mail : replies), value: target[key] }],
    );
    guard();
    await api.patch(operation, changes);
    const actual = await api.read();
    check(choices.every((key) => actual[key] === target[key]));
    check(isDeepStrictEqual(actual.signatures, prepared.signatures));
    return actual;
}
