import { deepStrictEqual, doesNotMatch, match, strictEqual } from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { test } from 'node:test';
import { setImmediate } from 'node:timers/promises';
import { createHandler, type ComposeItem } from '../src/addin/handler.js';

const origin = 'https://signatures.example.com';
const full = '<p>Jan Novák</p><img src="https://hagemann.cz/pf/pf.gif" width="600" height="240">';

function pendingResponse() {
    let resolve!: (response: Response) => void;
    const promise = new Promise<Response>((done) => {
        resolve = done;
    });
    return { resolve, promise };
}

function outlook(timeoutMs?: number) {
    const state = {
        composeType: 'newMail',
        coercionType: 'html',
        sender: 'Jan@Example.com',
        signature: 'Native signature',
        writes: 0,
        completions: 0,
        calls: [] as { url: string; options?: RequestInit }[],
        reply: (): Promise<Response> => Promise.resolve(Response.json({ html: full })),
    };
    const item: ComposeItem = {
        getComposeTypeAsync: (done) => done({ status: 'succeeded', value: state }),
        from: {
            getAsync: (done) =>
                done({ status: 'succeeded', value: { emailAddress: state.sender } }),
        },
        body: {
            setSignatureAsync(html, options, done) {
                strictEqual(options.coercionType, 'html');
                state.signature = html;
                state.writes++;
                done({ status: 'succeeded', value: undefined });
            },
        },
    };
    const runtime = {
        origin,
        item: () => item,
        token: () => Promise.resolve('test-only'),
        request(url, options) {
            state.calls.push({ url, options });
            return state.reply();
        },
    } satisfies Parameters<typeof createHandler>[0];
    const handler = createHandler(runtime, timeoutMs);
    function run(): Promise<void> {
        return new Promise((resolve) => {
            handler({
                completed() {
                    state.completions++;
                    resolve();
                },
            });
        });
    }
    return { state, item, runtime, run };
}

void test('the manifest subscribes only to new composition and sender changes, never draft edits or send', () => {
    const xml = readFileSync(new URL('../src/addin/manifest.xml', import.meta.url), 'utf8');
    match(xml, /<Permissions>ReadWriteItem<\/Permissions>/);
    deepStrictEqual(
        [...xml.matchAll(/<LaunchEvent Type="([^"]+)"/g)].map((m) => m[1]),
        ['OnNewMessageCompose', 'OnMessageFromChanged'],
    );
    doesNotMatch(xml, /ReadWriteMailbox|OnMessageSend|AppendOnSend/);
});

void test('new, reply and forward request the right complete signature without reading the message or recipients', async () => {
    const { state, run } = outlook();
    for (const composeType of ['newMail', 'reply', 'forward']) {
        state.composeType = composeType;
        await run();
        strictEqual(state.signature, full);
    }
    strictEqual(state.completions, 3);
    strictEqual(state.writes, 3);
    deepStrictEqual(
        state.calls.map(({ url }) => url),
        ['new', 'reply', 'reply'].map(
            (mode) => `${origin}/api/v1/signature?sender=jan%40example.com&mode=${mode}`,
        ),
    );
    deepStrictEqual(state.calls[0].options?.headers, { Authorization: 'Bearer test-only' });
    strictEqual(state.calls[0].options?.cache, 'no-store');
});

void test('reselecting From replaces exactly one signature, an old sender response is discarded', async () => {
    const { state, run } = outlook();
    await run();
    await run();
    strictEqual(state.signature, full);
    state.reply = () => {
        state.sender = 'eva@example.com';
        return Promise.resolve(Response.json({ html: full }));
    };
    await run();
    strictEqual(state.writes, 2);
    state.reply = () => Promise.resolve(Response.json({ html: '<b>Eva</b>' }));
    await run();
    strictEqual(state.signature, '<b>Eva</b>');
    strictEqual(state.writes, 3);
    match(state.calls.at(-1)!.url, /sender=eva%40example.com/);
});

void test('an event superseded within the same runtime cannot overwrite a more recent response', async () => {
    const { state, run } = outlook();
    const pending = pendingResponse();
    state.reply = () => pending.promise;
    const first = run();
    await setImmediate();
    state.reply = () => Promise.resolve(Response.json({ html: '<p>Current</p>' }));
    await run();
    pending.resolve(Response.json({ html: full }));
    await first;
    strictEqual(state.signature, '<p>Current</p>');
    strictEqual(state.completions, 2);
    strictEqual(state.writes, 1);
});

void test('no change for unsupported formats or failed Office/SSO calls, each event completes once', async () => {
    const { state, runtime, item, run } = outlook();
    state.coercionType = 'text';
    await run();
    state.coercionType = 'html';
    state.composeType = 'unknown';
    await run();
    state.composeType = 'newMail';
    runtime.token = () => Promise.reject(new Error('no consent'));
    await run();
    item.getComposeTypeAsync = (done) => done({ status: 'failed', value: state });
    await run();
    strictEqual(state.calls.length, 0);
    strictEqual(state.writes, 0);
    strictEqual(state.completions, 4);
});

void test('missing, untrusted or oversized responses and a network failure preserve the native signature', async () => {
    const { state, run } = outlook();
    for (const response of [
        new Response(null, { status: 204 }),
        Response.json({ html: full }, { status: 403 }),
        new Response('not json'),
        Response.json({}),
        Response.json({ html: '' }),
        Response.json({ html: 'a'.repeat(30_001) }),
    ]) {
        state.reply = () => Promise.resolve(response);
        await run();
    }
    state.reply = () => Promise.reject(new Error('offline'));
    await run();
    strictEqual(state.signature, 'Native signature');
    strictEqual(state.writes, 0);
    strictEqual(state.completions, 7);
});

void test('timeout completes the event and no late response writes to the item', async () => {
    const { state, run } = outlook(10);
    const pending = pendingResponse();
    state.reply = () => pending.promise;
    await run();
    pending.resolve(Response.json({ html: full }));
    await setImmediate();
    strictEqual(state.writes, 0);
    strictEqual(state.completions, 1);
});
