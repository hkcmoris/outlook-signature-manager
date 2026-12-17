import { deepStrictEqual, doesNotMatch, match, strictEqual } from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { test } from 'node:test';
import { setImmediate } from 'node:timers/promises';
import { fileURLToPath } from 'node:url';
import { runInNewContext } from 'node:vm';
import { FORMS_EMAIL, PILOT_EMAIL } from '@outlook-signature-manager/shared';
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
        ['skipped', ...Array<string>(5).fill('response'), 'fetch'],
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
    const readSender = item.from.getAsync.bind(item.from);
    item.from.getAsync = (done) => done(null);
    await run();
    item.from.getAsync = readSender;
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
    state.sender = PILOT_EMAIL;
    const userProfile = { emailAddress: PILOT_EMAIL };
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
            context: { mailbox: { item, userProfile } },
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
    state.sender = 'other@hagemann.cz';
    click();
    await setImmediate();
    match(result.textContent, /Pro tuto schránku zatím není centrální podpis zapnutý/);
    strictEqual(button.disabled, false);
    strictEqual(state.writes, 1);
    strictEqual(state.calls.length, 1);
    match(state.calls[0].url, /signature\?sender=.*&launch=manual$/);

    userProfile.emailAddress = state.sender;
    auth.getAccessToken = runtime.token;
    state.reply = () => Promise.resolve(new Response(null, { status: 204 }));
    click();
    await setImmediate();
    match(result.textContent, /Pro tuto schránku zatím není centrální podpis zapnutý/);
    state.reply = () => Promise.resolve(Response.json({ html: full }));
    click();
    await setImmediate();
    match(result.textContent, /Služba nepotvrdila připojení/);
    state.reply = () => Promise.reject(new Error('offline'));
    click();
    await setImmediate();
    match(result.textContent, /Služba není dostupná/);
    strictEqual(button.disabled, false);
    strictEqual(state.writes, 1);
    strictEqual(state.calls.length, 4);
    for (const { url } of state.calls.slice(1))
        strictEqual(
            url,
            origin + '/api/v1/signature?sender=other%40hagemann.cz&mode=activity&launch=manual',
        );
});

void test('only a manual connection check can prompt, retry SSO and report without changing a signature', async () => {
    const { state, item, runtime } = outlook();
    state.sender = 'jana.novakova@hagemann.cz';
    const userProfile = { emailAddress: state.sender };
    const prompts: Record<string, boolean>[] = [];
    let click!: () => void;
    const button = {
        disabled: true,
        textContent: '',
        addEventListener(_event: string, handler: () => void) {
            click = handler;
        },
    };
    const result = { textContent: '' };
    const explanation = { textContent: '' };
    const elements = new Map([
        ['#insert', button],
        ['#result', result],
        ['h1 + p', explanation],
    ]);
    runInNewContext(await bundleRuntime(), {
        Office: {
            onReady: () => Promise.resolve({ host: 'Outlook' }),
            context: { mailbox: { item, userProfile } },
            auth: {
                getAccessToken(options: Record<string, boolean>) {
                    prompts.push({ ...options });
                    return runtime.token();
                },
            },
        },
        document: {
            querySelector: (id: string) => elements.get(id),
            addEventListener: (_event: string, handler: () => void) => handler(),
        },
        fetch: runtime.request.bind(runtime),
        setTimeout,
        clearTimeout,
    });
    await setImmediate();
    strictEqual(button.textContent, 'Ověřit připojení');
    match(explanation.textContent, /nezmění zprávu ani podpis/);
    strictEqual(prompts.length, 0);
    runtime.token = () =>
        Promise.reject(Object.assign(new Error('private@example.test'), { code: 13006 }));
    click();
    click();
    await setImmediate();
    strictEqual(button.disabled, false);
    match(result.textContent, /sso-13006.*jednotnému přihlášení/);
    doesNotMatch(result.textContent, /private/);
    strictEqual(state.calls.length, 0);
    let accept!: (token: string) => void;
    runtime.token = () =>
        new Promise<string>((resolve) => {
            accept = resolve;
        });
    state.reply = () => Promise.resolve(new Response(null, { status: 204 }));
    click();
    await setImmediate();
    strictEqual(button.disabled, true);
    accept('test-only');
    await setImmediate();
    match(result.textContent, /Přihlášení přes Office proběhlo/);
    strictEqual(
        state.calls[0].url,
        origin + '/api/v1/signature?sender=jana.novakova%40hagemann.cz&mode=activity&launch=manual',
    );
    click();
    await setImmediate();
    state.sender = PILOT_EMAIL;
    accept('test-only');
    await setImmediate();
    match(result.textContent, /Odesílatel se změnil/);
    userProfile.emailAddress = PILOT_EMAIL;
    click();
    await setImmediate();
    match(result.textContent, /znovu otevřete panel/);
    strictEqual(prompts.length, 3);
    for (const options of prompts)
        deepStrictEqual(options, { allowSignInPrompt: true, allowConsentPrompt: true });
    strictEqual(state.calls.length, 1);
    strictEqual(state.writes, 0);
    strictEqual(state.signature, 'Native signature');
});

void test('unrecognized senders remain passive and the two pilot senders retain the signature path', async () => {
    const { state, item } = outlook();
    const handlers = new Map<string, ReturnType<typeof createHandler>>();
    let tokens = 0;
    const requests: string[] = [];
    const userProfile: { emailAddress?: string } = {};
    runInNewContext(await bundleRuntime(), {
        Office: {
            context: { mailbox: { item, userProfile } },
            auth: {
                getAccessToken: () => {
                    tokens++;
                    return Promise.resolve('test-only');
                },
            },
            actions: {
                associate: (name: string, handler: ReturnType<typeof createHandler>) =>
                    handlers.set(name, handler),
            },
        },
        setTimeout,
        clearTimeout,
        fetch: (url: string) => {
            requests.push(url);
            return Promise.resolve(new Response(null, { status: 204 }));
        },
    });
    const run = (name: string) =>
        new Promise<void>((resolve) => handlers.get(name)!({ completed: resolve }));
    state.sender = 'other@hagemann.cz';
    await run('onNewMessage');
    userProfile.emailAddress = 'another@hagemann.cz';
    await run('onSenderChanged');
    for (const address of [
        'other@example.test',
        PILOT_EMAIL + '.example',
        'a+tag@hagemann.cz',
        'name@sub.hagemann.cz',
        'a@@hagemann.sk',
        'name@hagemann.cz.test',
        '.a@hagemann.cz',
        'a..b@hagemann.cz',
        '',
    ]) {
        userProfile.emailAddress = address;
        state.sender = address;
        state.coercionType = 'html';
        await run('onNewMessage');
        state.coercionType = 'text';
        await run('onSenderChanged');
    }
    const readSender = item.from.getAsync.bind(item.from);
    item.from.getAsync = (done) => done(null);
    await run('onNewMessage');
    item.from.getAsync = readSender;
    strictEqual(tokens, 0);
    deepStrictEqual(requests, []);
    state.coercionType = 'html';
    for (const address of [PILOT_EMAIL, FORMS_EMAIL]) {
        state.sender = ' ' + address.toUpperCase() + ' ';
        await run('onSenderChanged');
        state.sender = 'other@hagemann.cz';
        await run('onSenderChanged');
    }
    strictEqual(tokens, 2);
    deepStrictEqual(
        requests,
        [PILOT_EMAIL, FORMS_EMAIL].map(
            (address) =>
                origin +
                '/api/v1/signature?sender=' +
                encodeURIComponent(address) +
                '&mode=new&launch=auto',
        ),
    );
    strictEqual(state.writes, 0);
    strictEqual(state.signature, 'Native signature');
});

void test('matched company profiles report activity once, without reading HTML or posting extra diagnostics', async () => {
    const { state, item, runtime } = outlook();
    const userProfile = { emailAddress: '' };
    const handlers = new Map<string, ReturnType<typeof createHandler>>();
    const prompts: Record<string, boolean>[] = [];
    const auth = {
        getAccessToken: (options: Record<string, boolean>) => {
            prompts.push({ ...options });
            return runtime.token();
        },
    };
    runInNewContext(await bundleRuntime(), {
        Office: {
            context: { mailbox: { item, userProfile } },
            auth,
            actions: {
                associate: (name: string, handler: ReturnType<typeof createHandler>) =>
                    handlers.set(name, handler),
            },
        },
        setTimeout,
        clearTimeout,
        fetch: runtime.request.bind(runtime),
    });
    const run = (name: string) =>
        new Promise<void>((resolve) => handlers.get(name)!({ completed: resolve }));
    const unexpected = Response.json({ html: full });
    state.reply = () => Promise.resolve(unexpected);
    state.sender = '  Jana.Novakova@HAGEMANN.CZ ';
    userProfile.emailAddress = 'jana.novakova@hagemann.cz';
    await run('onNewMessage');
    strictEqual(unexpected.bodyUsed, false);
    state.sender = 'peter@hagemann.sk';
    userProfile.emailAddress = ' PETER@HAGEMANN.SK ';
    state.composeType = 'reply';
    state.coercionType = 'text';
    state.reply = () => Promise.resolve(new Response(null, { status: 204 }));
    await run('onSenderChanged');
    state.coercionType = 'html';
    state.composeType = 'forward';
    state.reply = () => Promise.reject(new Error('offline'));
    await run('onNewMessage');
    state.reply = () => Promise.resolve(new Response(null, { status: 401 }));
    await run('onNewMessage');
    runtime.token = () => Promise.reject(Object.assign(new Error('no consent'), { code: 13005 }));
    await run('onNewMessage');
    runtime.token = () => {
        userProfile.emailAddress = 'different@hagemann.sk';
        return Promise.resolve('test-only');
    };
    await run('onNewMessage');
    userProfile.emailAddress = state.sender;
    runtime.token = () => {
        state.sender = 'different@hagemann.sk';
        return Promise.resolve('test-only');
    };
    await run('onSenderChanged');
    strictEqual(prompts.length, 7);
    for (const options of prompts)
        deepStrictEqual(options, { allowSignInPrompt: false, allowConsentPrompt: false });
    deepStrictEqual(
        state.calls.map((call) => call.url),
        ['jana.novakova%40hagemann.cz', ...Array<string>(3).fill('peter%40hagemann.sk')].map(
            (sender) =>
                origin + '/api/v1/signature?sender=' + sender + '&mode=activity&launch=auto',
        ),
    );
    for (const { options } of state.calls) {
        strictEqual(options?.method ?? 'GET', 'GET');
        strictEqual(options?.redirect, 'error');
        strictEqual(options?.credentials, 'omit');
        strictEqual(options?.cache, 'no-store');
        strictEqual(options?.body, undefined);
        strictEqual(new Headers(options?.headers).get('Authorization'), 'Bearer test-only');
    }
    strictEqual(state.writes, 0);
    strictEqual(state.signature, 'Native signature');
});

void test('a timed-out activity attempt completes once without late writing or reporting', async () => {
    const { state, runtime } = outlook();
    const response = pendingResponse();
    state.reply = () => response.promise;
    const handler = createHandler({ ...runtime, senderMode: () => 'activity' }, 15);
    await new Promise<void>((resolve) =>
        handler({
            completed() {
                state.completions++;
                resolve();
            },
        }),
    );
    const late = Response.json({ html: full });
    response.resolve(late);
    await setImmediate();
    strictEqual(state.calls.length, 1);
    strictEqual(state.completions, 1);
    strictEqual(late.bodyUsed, false);
    strictEqual(state.writes, 0);
    deepStrictEqual(state.reports, []);
});

void test('bundled Office runtime reports only allowlisted statuses with optional bearer headers', async () => {
    const script = await bundleRuntime();
    runInNewContext(script, { Office: null });
    const { item, state, runtime } = outlook();
    state.sender = PILOT_EMAIL;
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
    strictEqual(state.calls.length, 2);
    for (const call of state.calls) match(call.url, /&launch=auto$/);
    state.reply = () => Promise.resolve(new Response(null, { status: 204 }));
    await run('onNewMessage');
    strictEqual(state.writes, 2);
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
