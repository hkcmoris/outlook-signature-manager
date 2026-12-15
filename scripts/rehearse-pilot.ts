import {
    PILOT_EMAIL as email,
    PF_END,
    PF_HTML,
    type Dashboard,
} from '@outlook-signature-manager/shared';
import { type ComposeItem, createHandler } from '../apps/server/src/addin/handler.js';
import { inputFrom } from '../apps/server/src/signatures/html.js';
import { SignatureStore } from '../apps/server/src/signatures/store.js';

// The only network request reads a local dashboard. All campaign operations use a disposable DB.
const response = await fetch('http://127.0.0.1:3000/api/v1/dashboard', {
    redirect: 'error',
    headers: { 'X-Signature-Admin': '1' },
    signal: AbortSignal.timeout(5000),
});
if (!response.ok) throw new Error('Zkontrolujte místní server na portu 3000.');
const dashboard = (await response.json()) as Dashboard;
const account = dashboard.accounts.find((a) => a.email === email);
const version = account?.versions.find((v) => v.id === account.verifiedId && v.verifiedAt);
if (dashboard.mode !== 'pilot' || !version || account?.status !== 'verified' || account.conflict) {
    throw new Error('Nejdřív ověřte podpis v pilotní administraci a vyřešte případné konflikty.');
}

let now = Date.parse(PF_END) - 1;
const store = new SignatureStore('pilot', ':memory:', true, () => new Date(now));
try {
    const pending = store.change(0, { action: 'import', email, input: inputFrom({ ...version }) });
    const { id } = pending.accounts[0].versions[0];
    store.change(1, { action: 'verify', email, version: id });
    store.change(2, { action: 'assign', target: { email } });

    let content: string | null = null;
    let composeType = 'newMail';
    const item: ComposeItem = {
        from: { getAsync: (done) => done({ status: 'succeeded', value: { emailAddress: email } }) },
        getComposeTypeAsync: (done) =>
            done({ status: 'succeeded', value: { composeType, coercionType: 'html' } }),
        body: {
            setSignatureAsync(html, _options, done) {
                content = html;
                done({ status: 'succeeded', value: undefined });
            },
        },
    };
    const handler = createHandler({
        item: () => item,
        token: () => Promise.resolve('simulation'),
        origin: 'https://example.invalid',
        request: (url) => {
            const params = new URL(url).searchParams;
            const mode = params.get('mode');
            if (mode !== 'new' && mode !== 'reply') throw new Error('Neznámý typ zprávy.');
            const html = store.signature(params.get('sender') ?? '', mode);
            return Promise.resolve(
                html ? Response.json({ html }) : new Response(null, { status: 204 }),
            );
        },
    });
    for (const active of [true, false]) {
        if (!active) now = Date.parse(PF_END);
        for (composeType of ['newMail', 'reply', 'forward']) {
            content = null;
            const original = composeType === 'newMail' ? version.newPreview : version.replyPreview;
            const expected = active && original ? original + PF_HTML : original;
            for (let repeat = 0; repeat < 2; repeat++) {
                await new Promise<void>((resolve) => handler({ completed: resolve }));
                if (content !== expected) throw new Error('Neshoda s ověřeným náhledem.');
            }
            console.log(
                new Date(now).toISOString(),
                composeType,
                original ? (active ? '1× PF' : 'původní podpis') : 'bez zásahu',
            );
        }
    }
    console.log('Simulace prošla. Pilotní data, Outlook i pravidla Exchange zůstaly beze změny.');
} finally {
    store.close();
}
