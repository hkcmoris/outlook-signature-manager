import { LUCIE_EMAIL, PILOT_EMAIL } from '@outlook-signature-manager/shared';

export type RoamingData = {
    newMessage: string;
    replyAndForward: string;
    signatures: { name: string; html: string; text: string; rtf?: string }[];
};

// Match the add-in's canonical sender addresses before interpolating a URL path.
const memberAddress = /^(?=.{1,64}@)[a-z0-9_'-]+(?:\.[a-z0-9_'-]+)*@hagemann\.(?:cz|sk)$/;
const listKey = 'roaming_signature_list';
const newKey = 'roaming_new_signature';
const replyKey = 'roaming_reply_signature';
const settings = [listKey, newKey, replyKey];
const pilotSignatures = ['OM', 'PF26'];
const mib = 1024 * 1024;

type ReadIssue =
    | 'request'
    | 'access'
    | 'throttled'
    | 'http'
    | 'response'
    | 'index-size'
    | 'default-size'
    | 'unused-size'
    | 'total-size'
    | 'record-count'
    | 'response-shape'
    | 'index'
    | 'missing-settings'
    | 'names'
    | 'defaults'
    | 'signature'
    | 'missing-formats';

// Keep only a fixed diagnostic. Upstream messages and JSON can contain personal data.
export class OutlookReadError extends Error {
    constructor(readonly issue: ReadIssue) {
        super('Outlook roaming signature read failed');
    }
}

function assertValid(condition: unknown): asserts condition {
    if (!condition) throw new Error('Invalid Outlook settings');
}

function object(value: unknown): value is Record<string, unknown> {
    return value !== null && typeof value === 'object' && !Array.isArray(value);
}

async function readArray(response: Response, maxBytes: number, sizeIssue: ReadIssue) {
    if (response.status !== 200 || response.redirected) {
        await response.body?.cancel();
        throw new Error('Unexpected Outlook response');
    }
    if (Number(response.headers.get('content-length')) > maxBytes) {
        await response.body?.cancel();
        throw new OutlookReadError(sizeIssue);
    }
    assertValid(response.body);
    // Count decoded bytes even for compressed or chunked responses. Reject corrupt UTF-8.
    const decoder = new TextDecoder('utf-8', { fatal: true });
    let json = '';
    let size = 0;
    for await (const chunk of response.body) {
        size += chunk.byteLength;
        if (size > maxBytes) throw new OutlookReadError(sizeIssue);
        json += decoder.decode(chunk, { stream: true });
    }
    const records: unknown = JSON.parse(json + decoder.decode());
    if (!Array.isArray(records)) throw new OutlookReadError('response-shape');
    if (records.length > 3) throw new OutlookReadError('record-count');
    return { records: records as unknown[], size };
}

function parseSettings(records: unknown[], email: string, signature?: string): Map<string, string> {
    const values = new Map<string, string>();
    for (const record of records) {
        assertValid(object(record));
        const { name, scope, value, parentSetting, secondaryKey } = record;
        assertValid(typeof scope === 'string' && scope.toLowerCase() === email);
        assertValid(typeof name === 'string' && typeof value === 'string');
        let key = name.toLowerCase();
        if (signature) {
            assertValid(name === signature && parentSetting === listKey && value.trim());
            assertValid(secondaryKey === 'htm' || secondaryKey === 'txt' || secondaryKey === 'rtf');
            key = secondaryKey;
        } else {
            assertValid(settings.includes(key));
            assertValid(parentSetting == null || parentSetting === '');
            // Outlook may echo the setting name with different casing on index rows.
            assertValid(
                secondaryKey == null ||
                    secondaryKey === '' ||
                    (typeof secondaryKey === 'string' && secondaryKey.toLowerCase() === key),
            );
        }
        assertValid(!values.has(key));
        values.set(key, value);
    }
    return values;
}

function signatureNames(list: string, pinnedPilot: boolean): string[] {
    const names = list === '' ? [] : list.split(',');
    if (pinnedPilot) {
        assertValid(
            names.length === pilotSignatures.length &&
                pilotSignatures.every((name) => names.includes(name)),
        );
        return pilotSignatures;
    }

    // Validate the entire mailbox-bound list before requesting any individual signature.
    assertValid(names.length <= 10);
    const seen = new Set<string>();
    for (const name of names) {
        assertValid(name.length <= 120 && name.trim() === name);
        assertValid(/^[\p{L}\p{N}][\p{L}\p{M}\p{N}\p{Pd}\p{Zs}_().@+'’&]*$/u.test(name));
        const key = name.normalize('NFKC').toLowerCase();
        assertValid(!key.startsWith('roaming_') && !seen.has(key));
        seen.add(key);
    }
    return names;
}

async function readMailbox(
    email: string,
    token: string,
    request: typeof fetch,
    pinnedPilot = false,
): Promise<RoamingData> {
    if (!memberAddress.test(email)) throw new Error('Outlook roaming signature read failed');
    const endpoint = `https://outlook.office.com/ows/${email}/v1/OutlookCloudSettings/settings`;
    const signal = AbortSignal.timeout(30_000);
    let remaining = 4 * mib - 1;
    let issue: ReadIssue = 'request';
    async function read(signature?: string, isDefault = false) {
        issue = 'request';
        const query = signature ? encodeURIComponent(signature) : settings.join(',');
        const response = await request(`${endpoint}?settingname=${query}`, {
            method: 'GET',
            headers: {
                Authorization: `Bearer ${token}`,
                ...(signature && { 'x-islargesetting': 'true' }),
            },
            credentials: 'omit',
            redirect: 'error',
            cache: 'no-store',
            signal,
        });
        issue = 'response';
        if (response.status === 401 || response.status === 403) issue = 'access';
        else if (response.status === 429) issue = 'throttled';
        else if (response.status !== 200) issue = 'http';
        // An old, unused signature may contain a large embedded greeting. It is
        // archived verbatim, but never used as the source for a new default.
        const limit = !signature ? 16 * 1024 : isDefault || pinnedPilot ? 2 * mib : 4 * mib;
        const sizeIssue = !signature ? 'index-size' : isDefault ? 'default-size' : 'unused-size';
        const { records, size } = await readArray(
            response,
            Math.min(remaining, limit),
            remaining < limit ? 'total-size' : sizeIssue,
        );
        remaining -= size;
        issue = signature ? 'signature' : 'index';
        return parseSettings(records, email, signature);
    }

    try {
        assertValid(token && !/\s/.test(token));
        const index = await read();
        const list = index.get(listKey);
        const newMessage = index.get(newKey);
        const replyAndForward = index.get(replyKey);
        issue = 'missing-settings';
        assertValid(
            list !== undefined && newMessage !== undefined && replyAndForward !== undefined,
        );
        issue = 'names';
        const names = signatureNames(list, pinnedPilot);
        issue = 'defaults';
        assertValid(
            [newMessage, replyAndForward].every(
                (value) => names.includes(value) || (!pinnedPilot && value === ''),
            ),
        );

        const originals: RoamingData['signatures'] = [];
        for (const name of names) {
            const parts = await read(name, name === newMessage || name === replyAndForward);
            const html = parts.get('htm');
            const text = parts.get('txt');
            const rtf = parts.get('rtf');
            issue = 'missing-formats';
            assertValid(html && text);
            originals.push({ name, html, text, ...(rtf && { rtf }) });
        }
        return { newMessage, replyAndForward, signatures: originals };
    } catch (error) {
        if (error instanceof OutlookReadError) throw error;
        throw new OutlookReadError(issue);
    }
}

export function readRoaming(token: string, request: typeof fetch = fetch): Promise<RoamingData> {
    return readMailbox(PILOT_EMAIL, token, request, true);
}

export function readLucie(token: string, request: typeof fetch = fetch): Promise<RoamingData> {
    return readMember(LUCIE_EMAIL, token, request);
}

// The caller binds the verified Office identity to this address in the fresh group roster.
export function readMember(
    email: string,
    token: string,
    request: typeof fetch = fetch,
): Promise<RoamingData> {
    return readMailbox(email, token, request);
}
