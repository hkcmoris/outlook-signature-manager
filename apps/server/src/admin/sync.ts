import { randomUUID } from 'node:crypto';
import { renameSync, rmSync, writeFileSync } from 'node:fs';
import { isAbsolute, join } from 'node:path';
import { FORMS_EMAIL, PILOT_EMAIL } from '@outlook-signature-manager/shared';
import { groupId as expectedGroup, validRoster } from '../signatures/directory.js';
import { adminClient } from './entra.js';

const graph = 'https://graph.microsoft.com';
const select = '$select=id,displayName,mail';
const guid = /^[0-9a-f]{8}(?:-[0-9a-f]{4}){3}-[0-9a-f]{12}$/;
const intervalMs = 15 * 60_000;

interface Member {
    oid: string;
    email: string;
    name: string;
    inGroup: boolean;
}

interface SyncOptions {
    client?: ReturnType<typeof adminClient>;
    request?: typeof fetch;
    signal?: AbortSignal;
}

class SyncError extends Error {}

function assertValid(condition: unknown): asserts condition {
    if (!condition) throw new SyncError('Directory sync: invalid response or configuration');
}

function object(value: unknown): value is Record<string, unknown> {
    return value !== null && typeof value === 'object' && !Array.isArray(value);
}

function member(value: Record<string, unknown>): Member {
    const { id, mail, displayName } = value;
    assertValid(typeof id === 'string');
    if (typeof mail !== 'string' || typeof displayName !== 'string')
        throw new SyncError('Directory sync: incomplete member profile');
    return {
        oid: id.toLowerCase(),
        email: mail.trim().toLowerCase(),
        name: displayName.trim(),
        inGroup: true,
    };
}

export async function syncDirectory(
    folder: string,
    groupId: string,
    pilotOID: string,
    formsOID: string,
    options: SyncOptions = {},
): Promise<{ memberCount: number; total: number; syncedAt: string }> {
    const request = options.request ?? fetch;
    const deadline = AbortSignal.timeout(45_000);
    async function read(url: string, init: RequestInit): Promise<Record<string, unknown>> {
        const signals = [deadline, AbortSignal.timeout(8000)];
        if (options.signal) signals.push(options.signal);
        const response = await request(url, {
            ...init,
            redirect: 'error',
            signal: AbortSignal.any(signals),
        });
        if (response.status !== 200 || response.redirected) {
            const source = url.startsWith(graph) ? 'Graph' : 'Entra';
            throw new SyncError(`Directory sync: ${source} HTTP ${response.status}`);
        }
        const data: unknown = await response.json();
        assertValid(object(data) && !('error' in data));
        return data;
    }

    try {
        const { tenant, client, tokenUrl, assertion } = options.client ?? adminClient();
        assertValid(
            isAbsolute(folder) &&
                groupId === expectedGroup &&
                pilotOID !== formsOID &&
                [tenant, client, pilotOID, formsOID].every(
                    (id) => guid.test(id) && /[1-9a-f]/.test(id),
                ) &&
                tokenUrl === `https://login.microsoftonline.com/${tenant}/oauth2/v2.0/token`,
        );
        const token = await read(tokenUrl, {
            method: 'POST',
            body: new URLSearchParams({
                client_id: client,
                grant_type: 'client_credentials',
                scope: graph + '/.default',
                client_assertion_type: 'urn:ietf:params:oauth:client-assertion-type:jwt-bearer',
                client_assertion: await assertion(),
            }),
        });
        assertValid(typeof token.access_token === 'string' && token.access_token.trim());
        const headers = {
            Authorization: 'Bearer ' + token.access_token,
            ConsistencyLevel: 'eventual',
        };
        const endpoint = `${graph}/v1.0/groups/${groupId}/members`;
        let url = endpoint + '?' + select + '&$count=true';
        const pages = new Set<string>();
        const members = new Map<string, Member>();
        let expected = 0;
        let received = 0;
        while (url) {
            // Never forward the bearer token to another resource, even via a continuation.
            assertValid(
                url.startsWith(endpoint + '?') &&
                    !url.includes('#') &&
                    !pages.has(url) &&
                    pages.size < 50,
            );
            pages.add(url);
            const page = await read(url, { headers });
            const count = page['@odata.count'];
            if (pages.size === 1) {
                assertValid(typeof count === 'number' && Number.isSafeInteger(count) && count >= 0);
                expected = count;
            } else assertValid(count === undefined || count === expected);
            assertValid(Array.isArray(page.value));
            received += page.value.length;
            assertValid(received <= expected);
            for (const entry of page.value as unknown[]) {
                assertValid(object(entry) && typeof entry['@odata.type'] === 'string');
                if (entry['@odata.type'] !== '#microsoft.graph.user') continue;
                const user = member(entry);
                assertValid(!members.has(user.oid));
                members.set(user.oid, user);
            }
            const next = page['@odata.nextLink'];
            assertValid(next === undefined || (typeof next === 'string' && next.length > 0));
            url = next ?? '';
        }
        assertValid(received === expected);
        const memberCount = members.size;
        // The two pinned direct assignments do not require a separate user-directory lookup.
        for (const direct of [
            { oid: pilotOID, email: PILOT_EMAIL, name: 'Ondřej Moravec' },
            { oid: formsOID, email: FORMS_EMAIL, name: 'Formuláře HAGEMANN' },
        ]) {
            const user = members.get(direct.oid);
            if (user) assertValid(user.email === direct.email);
            else members.set(direct.oid, { ...direct, inGroup: false });
        }
        const syncedAt = new Date().toISOString();
        const roster = { groupId, syncedAt, memberCount, members: [...members.values()] };
        assertValid(validRoster(roster, Date.now()));
        options.signal?.throwIfAborted();
        deadline.throwIfAborted();
        const temporary = join(folder, 'roster-' + randomUUID() + '.tmp');
        try {
            writeFileSync(temporary, JSON.stringify(roster), {
                flag: 'wx',
                mode: 0o600,
                flush: true,
            });
            renameSync(temporary, join(folder, 'roster.json'));
        } finally {
            rmSync(temporary, { force: true });
        }
        return { memberCount, total: members.size, syncedAt };
    } catch (error) {
        if (error instanceof SyncError) throw error;
        throw new SyncError('Directory sync: unavailable');
    }
}

export function startDirectorySync(
    folder: string,
    groupId: string,
    pilotOID: string,
    formsOID: string,
): () => void {
    const controller = new AbortController();
    let running = false;
    const run = () => {
        if (running) return;
        running = true;
        void syncDirectory(folder, groupId, pilotOID, formsOID, { signal: controller.signal })
            .catch((error: unknown) => {
                // stdout is reserved for the Windows service port handshake.
                if (!controller.signal.aborted)
                    console.error(
                        error instanceof SyncError ? error.message : 'Directory sync failed',
                    );
            })
            .finally(() => {
                running = false;
            });
    };
    run();
    const timer = setInterval(run, intervalMs).unref();
    return () => {
        clearInterval(timer);
        controller.abort();
    };
}
