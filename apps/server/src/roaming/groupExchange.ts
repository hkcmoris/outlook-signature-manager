import { randomUUID } from 'node:crypto';
import { existsSync, linkSync, lstatSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { isAbsolute, join } from 'node:path';
import { PF_END } from '@outlook-signature-manager/shared';

type Request = { id: string; oid: string; email: string; action: 'exclude' | 'revert' };
type Result = 'ready' | 'waiting' | 'error';

const guid = /^[a-f0-9]{8}(?:-[a-f0-9]{4}){3}-[a-f0-9]{12}$/;
const address = /^[a-z0-9._%+'-]+@hagemann\.(cz|sk)$/;
const end = Date.parse(PF_END);

function read(path: string): Record<string, unknown> {
    const stat = lstatSync(path);
    if (!stat.isFile() || stat.size > 2048) throw new Error('Invalid Exchange record');
    const value: unknown = JSON.parse(readFileSync(path, 'utf8'));
    if (!value || typeof value !== 'object' || Array.isArray(value))
        throw new Error('Invalid Exchange record');
    return value as Record<string, unknown>;
}

function matches(record: Record<string, unknown>, request: Request): boolean {
    return (
        record.id === request.id &&
        record.oid === request.oid &&
        record.email === request.email &&
        record.action === request.action
    );
}

// Publish once without replacing an earlier intent, even on a concurrent retry.
function publish(path: string, request: Request) {
    if (!existsSync(path)) {
        const temp = path + '.' + randomUUID() + '.tmp';
        try {
            writeFileSync(temp, JSON.stringify(request), { flag: 'wx', mode: 0o600, flush: true });
            linkSync(temp, path);
        } catch (error) {
            if (!existsSync(path)) throw error;
        } finally {
            rmSync(temp, { force: true });
        }
    }
    if (!matches(read(path), request)) throw new Error('Conflicting Exchange request');
}

export function groupExchange(directory: string, clock = Date.now): (request: Request) => Result {
    return ({ id, oid, email, action }) => {
        try {
            const now = clock();
            if (
                !isAbsolute(directory) ||
                !['requests', 'receipts'].every((name) =>
                    lstatSync(join(directory, name)).isDirectory(),
                ) ||
                ![id, oid].every(
                    (v) => typeof v === 'string' && guid.test(v) && /[1-9a-f]/.test(v),
                ) ||
                typeof email !== 'string' ||
                email.indexOf('@') > 64 ||
                !address.test(email) ||
                !Number.isSafeInteger(now) ||
                (action !== 'exclude' && action !== 'revert') ||
                (action === 'exclude' && now >= end)
            )
                return 'error';

            const request = { id, oid, email, action };
            const name = id + '.' + action + '.json';
            const opposite = action === 'exclude' ? 'revert' : 'exclude';
            const other = join(directory, 'requests', id + '.' + opposite + '.json');
            // A cancellation is a permanent tombstone, including when it arrives first.
            if (
                existsSync(other) &&
                (action === 'exclude' || !matches(read(other), { ...request, action: opposite }))
            )
                return 'error';
            publish(join(directory, 'requests', name), request);
            if (existsSync(join(directory, 'receipts', 'suspended'))) return 'error';
            const path = join(directory, 'receipts', name);
            if (!existsSync(path)) return 'waiting';
            const receipt = read(path);
            const { status, since, checked } = receipt;
            if (
                !matches(receipt, request) ||
                (status !== 'ready' && status !== 'waiting') ||
                typeof since !== 'number' ||
                typeof checked !== 'number' ||
                !Number.isSafeInteger(since) ||
                !Number.isSafeInteger(checked) ||
                since <= 0 ||
                since > checked ||
                checked > now ||
                (action === 'exclude' && existsSync(other))
            )
                return 'error';
            if (status === 'waiting') return 'waiting';
            if (
                action === 'exclude' &&
                (checked - since < 30 * 60_000 || now - checked >= 10 * 60_000)
            )
                return 'waiting';
            return 'ready';
        } catch {
            return 'error';
        }
    };
}
