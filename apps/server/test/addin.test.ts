import { deepStrictEqual, doesNotMatch, match, strictEqual } from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { test } from 'node:test';
import { setImmediate } from 'node:timers/promises';
import { fileURLToPath } from 'node:url';
import { runInNewContext } from 'node:vm';
import { build } from 'esbuild';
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
        reports: [] as { status: string; token?: string }[],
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
        report(status, token): Promise<void> {
            state.reports.push({ status, token });
            return Promise.resolve();
        },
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

void test('web Outlook initializes Office.js while classic uses the standalone event bundle', () => {
    const page = readFileSync(new URL('../src/addin/runtime.html', import.meta.url), 'utf8');
    const library = page.indexOf('https://appsforoffice.microsoft.com/lib/1/hosted/office.js');
    const ready = page.indexOf('Office.onReady()');
    const handlers = page.indexOf('/addin/runtime.js');
    strictEqual(library >= 0 && library < ready && ready < handlers, true);
});

void test('the manifest subscribes only to new composition and sender changes, never draft edits or send', () => {
    const xml = readFileSync(new URL('../src/addin/manifest.xml', import.meta.url), 'utf8');
    match(xml, /<Permissions>ReadWriteItem<\/Permissions>/);
    match(
        xml,
        /MessageComposeCommandSurface[\s\S]+ShowTaskpane[\s\S]+SourceLocation resid="WebRuntime"/,
    );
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
    deepStrictEqual(
        state.reports,
        ['applied-new', 'applied-reply', 'applied-reply'].map((status) => ({
            status,
            token: 'test-only',
        })),
    );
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
    deepStrictEqual(
        state.reports.map((r) => r.status),
        ['applied-new', 'applied-new', 'changed', 'applied-new'],
    );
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
    deepStrictEqual(
        state.reports.map((r) => r.status),
        ['applied-new'],
    );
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
    deepStrictEqual(
        state.reports.map((r) => r.status),
        ['format', 'type', 'sso', 'compose'],
    );
    strictEqual(
        state.reports.every((r) => !r.token),
        true,
    );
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
    deepStrictEqual(
        state.reports.map((r) => r.status),
        [...Array<string>(6).fill('response'), 'fetch'],
    );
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
    deepStrictEqual(
        state.reports.map((r) => r.status),
        ['timeout'],
    );
});

void test('only safe numeric error codes are reported, even with missing Office results', async () => {
    const { state, runtime, item, run } = outlook();
    for (const code of [13000, 13099, 13100, 12999, 13000.5, '13001@example.test']) {
        runtime.token = () =>
            Promise.reject(Object.assign(new Error('private@example.test'), { code }));
        await run();
    }
    runtime.token = () => Promise.resolve('test-only');
    for (const code of [1, 99999, 100000, -1, 2.5]) {
        item.body.setSignatureAsync = (_html, _options, done) =>
            done({ status: 'failed', error: { code }, value: undefined });
        await run();
    }
    item.from.getAsync = (done) => done(null);
    await run();
    item.getComposeTypeAsync = (done) => done(null);
    await run();
    strictEqual(state.completions, 13);
    deepStrictEqual(
        state.reports.map((r) => r.status),
        [
            'sso-13000',
            'sso-13099',
            'sso',
            'sso',
            'sso',
            'sso',
            'write-1',
            'write-99999',
            'write',
            'write',
            'write',
            'sender',
            'compose',
        ],
    );
});

void test('success requires the write callback, slow or failed diagnostics do not delay completion indefinitely', async () => {
    const { state, runtime, item, run } = outlook();
    let done!: () => void;
    item.body.setSignatureAsync = (_html, _options, callback) => {
        done = () => callback({ status: 'succeeded', value: undefined });
    };
    const first = run();
    await setImmediate();
    strictEqual(state.reports.length, 0);
    done();
    await first;
    deepStrictEqual(
        state.reports.map((r) => r.status),
        ['applied-new'],
    );
    state.coercionType = 'text';
    runtime.report = () => Promise.reject(new Error('offline'));
    await run();
    runtime.report = () => new Promise<void>(() => {});
    await run();
    strictEqual(state.completions, 3);
});

async function bundleRuntime() {
    const result = await build({
        entryPoints: [fileURLToPath(new URL('../src/addin/runtime.ts', import.meta.url))],
        format: 'iife',
        bundle: true,
        write: false,
        target: 'es2016',
        define: { ADDIN_ORIGIN: JSON.stringify(origin) },
    });
    return result.outputFiles[0].text;
}

void test('the pane waits for a click and never reports a manual insert as an automatic event', async () => {
    const { state, item, runtime } = outlook();
    let click!: () => void;
    const button = {
        disabled: true,
        addEventListener(event: string, handler: () => void) {
            strictEqual(event, 'click');
            click = handler;
        },
    };
    const result = { textContent: '' };
    const auth = { getAccessToken: runtime.token };
    runInNewContext(await bundleRuntime(), {
        Office: {
            onReady: () => Promise.resolve({ host: 'Outlook' }),
            context: { mailbox: { item } },
            auth,
            actions: { associate() {} },
        },
        document: {
            querySelector: (id: string) => (id === '#insert' ? button : result),
            addEventListener: (_event: string, handler: () => void) => handler(),
        },
        fetch: (url: string, options: RequestInit) => runtime.request(url, options),
        setTimeout,
        clearTimeout,
    });
    await setImmediate();
    strictEqual(state.calls.length, 0);
    strictEqual(button.disabled, false);
    click();
    click();
    strictEqual(button.disabled, true);
    await setImmediate();
    strictEqual(state.writes, 1);
    strictEqual(state.signature, full);
    strictEqual(button.disabled, false);
    match(result.textContent, /potvrdil vložení/);
    auth.getAccessToken = () =>
        Promise.reject(Object.assign(new Error('private@example.test'), { code: 13005 }));
    click();
    await setImmediate();
    match(result.textContent, /sso-13005/);
    doesNotMatch(result.textContent, /private/);
    strictEqual(state.writes, 1);
    strictEqual(state.calls.length, 1);
    match(state.calls[0].url, /signature\?sender=/);
});

void test('bundled Office runtime reports only allowlisted statuses with optional bearer headers', async () => {
    const script = await bundleRuntime();
    runInNewContext(script, { Office: null });
    const { item, state, runtime } = outlook();
    const handlers = new Map<string, ReturnType<typeof createHandler>>();
    const office = {
        context: { mailbox: { item } },
        auth: { getAccessToken: runtime.token },
        actions: {
            associate: (name: string, handler: ReturnType<typeof createHandler>) =>
                handlers.set(name, handler),
        },
    };
    const reports: { url: string; options: RequestInit }[] = [];
    runInNewContext(script, {
        Office: office,
        setTimeout,
        clearTimeout,
        fetch: (url: string, options: RequestInit) => {
            if (url.includes('?sender=')) return runtime.request(url, options);
            reports.push({ url, options });
            return Promise.resolve(new Response(null, { status: 204 }));
        },
    });
    const run = (name: string) =>
        new Promise<void>((resolve) => handlers.get(name)!({ completed: resolve }));
    await run('onNewMessage');
    state.composeType = 'reply';
    await run('onSenderChanged');
    office.auth.getAccessToken = () =>
        Promise.reject(Object.assign(new Error('private@example.test'), { code: 13005 }));
    await run('onNewMessage');
    deepStrictEqual(
        reports.map((r) => r.url),
        ['applied-new', 'applied-reply', 'sso-13005'].map(
            (status) => origin + '/api/v1/signature?event=' + status,
        ),
    );
    for (const { options } of reports) {
        strictEqual(options.credentials, 'omit');
        strictEqual(options.cache, 'no-store');
        strictEqual(options.redirect, 'error');
        strictEqual(options.method, 'GET');
        strictEqual(options.body, undefined);
    }
    deepStrictEqual(
        reports.map((r) => new Headers(r.options.headers).get('Authorization')),
        ['Bearer test-only', 'Bearer test-only', null],
    );
});
