import {
    PILOT_EMAIL as email,
    PF_END,
    PF_HTML,
    type Dashboard,
} from '@outlook-signature-manager/shared';
import { type ComposeItem, createHandler } from '../apps/server/src/addin/handler.js';
import { inputFrom } from '../apps/server/src/signatures/html.js';
import { SignatureStore } from '../apps/server/src/signatures/store.js';

// All campaign operations use a disposable DB. On WIN-ABRA read through the
// same read-only store as the add-in without exporting any signature data.
async function readPilot(): Promise<Dashboard> {
    if (process.argv[2] === '--read-only') {
        const path = process.argv[3];
        if (!path) throw new Error('Chybí cesta k pilotní databázi.');
        const reader = new SignatureStore('pilot', path, false, undefined, true);
        try {
            const state = reader.dashboard();
            const pilot = state.accounts.find((a) => a.email === email);
            const current = pilot?.versions.find((v) => v.id === pilot.verifiedId);
            if (!pilot || !current?.verifiedAt || pilot.baselineId)
                throw new Error('Kontrola vyžaduje ověřený účet před kampaní.');
            for (const mode of ['new', 'reply'] as const) {
                const html = reader.signature(email, mode);
                const expected = mode === 'new' ? current.newPreview : current.replyPreview;
                if (html !== (expected || null)) throw new Error('Neshoda s ověřenou verzí.');
                console.log(mode, 'verified version', pilot.versions.indexOf(current) + 1);
            }
            return state;
        } finally {
            reader.close();
        }
    }
    const response = await fetch('http://127.0.0.1:3000/api/v1/dashboard', {
        redirect: 'error',
        headers: { 'X-Signature-Admin': '1' },
        signal: AbortSignal.timeout(5000),
    });
    if (!response.ok) throw new Error('Zkontrolujte místní server na portu 3000.');
    return (await response.json()) as Dashboard;
}
const dashboard = await readPilot();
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
