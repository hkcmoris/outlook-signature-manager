/// <reference types="node" />
import { doesNotMatch, match, strictEqual } from 'node:assert/strict';
import { test } from 'node:test';
import { createElement } from 'react';
import { renderToStaticMarkup } from 'react-dom/server';
import {
    FORMS_EMAIL,
    LUCIE_EMAIL,
    PF_END,
    PF_HTML,
    PILOT_EMAIL,
    type RoamingStatus,
} from '@outlook-signature-manager/shared';
import { RoamingSignatures } from './RoamingSignatures.js';

const waiting: RoamingStatus = {
    state: 'waiting',
    attemptedAt: null,
    syncedAt: null,
    snapshot: null,
};
const loaded: RoamingStatus = {
    state: 'ok',
    attemptedAt: '2026-12-17T09:30:00Z',
    syncedAt: '2026-12-17T09:31:00Z',
    snapshot: {
        digest: 'test',
        createdAt: '2026-12-17T08:00:00Z',
        newMessage: 'Úplný',
        replyAndForward: 'Krátký',
        signatures: [
            {
                name: 'Úplný',
                formats: ['htm', 'txt', 'rtf'],
                preview: '<p>První</p>',
                text: '<img>',
            },
            { name: 'Krátký', formats: ['htm', 'txt'], preview: '<p>Druhý</p>', text: 'Pozdrav' },
        ],
    },
};

function render(roaming?: RoamingStatus, email = PILOT_EMAIL) {
    return renderToStaticMarkup(
        createElement(RoamingSignatures, {
            account: { email, roaming },
            controls: {
                busy: false,
                submit: () => {
                    throw new Error('Rendering must never trigger a change');
                },
            },
        }),
    );
}

void test('the cloud section depends on the authorized response, including members and direct assignments', () => {
    strictEqual(render(), '');
    strictEqual(render(undefined, LUCIE_EMAIL), '');
    strictEqual(render(undefined, 'other@example.test'), '');
    for (const address of [PILOT_EMAIL, LUCIE_EMAIL, FORMS_EMAIL, 'member@example.test']) {
        const html = render({ ...loaded, automatic: true }, address);
        match(html, /Náhled podpisu Úplný/);
        match(html, /Náhled podpisu Krátký/);
        match(html, /Pouze ke čtení/);
        match(html, /15 minut/);
        doesNotMatch(html, /Jednorázový test|<button|<form/);
    }
    const pending = render(waiting);
    match(pending, /Čeká na první načtení/);
    match(pending, /Doplněk načítá podpisy automaticky při psaní/);
    match(pending, /15 minut/);
    doesNotMatch(pending, /<iframe|Výchozí pro|Poslední pokus|Invalid Date/);
    const consent = render({ ...waiting, state: 'consent', attemptedAt: loaded.attemptedAt });
    match(consent, /Chybí souhlas/);
    match(consent, /MailboxSettings.Read/);
    doesNotMatch(consent, /Poslední úspěšné načtení|<iframe/);
});

void test('a detail digest loads the selected version without displaying stale inline data', () => {
    const detailDigest = 'a'.repeat(64);
    const markup = render({ ...loaded, detailDigest }, 'member@example.test');
    match(markup, /Načítám uloženou kopii/);
    doesNotMatch(markup, /aaaa|Krátký|iframe|Výchozí pro|žádné cloudové/);
    const failed = render({ ...waiting, state: 'error', detailDigest });
    match(failed, /kopie může být zastaralá/);
    match(failed, /Načítám uloženou kopii/);
});

void test('the one-time test reports consent only when confirmed and never prompts the user', () => {
    const trial = { ...waiting, automatic: false };
    const pending = render(trial, LUCIE_EMAIL);
    match(pending, /Jednorázový test/);
    match(pending, /nežádá o souhlas a pokus automaticky neopakuje/);
    match(pending, /Čeká na první načtení/);
    doesNotMatch(pending, /15 minut|za minutu|Chybí souhlas|Bez podpisu/);
    const failed = render({ ...trial, state: 'error' }, LUCIE_EMAIL);
    match(failed, /Načtení se nezdařilo/);
    doesNotMatch(failed, /Chybí souhlas|MailboxSettings.Read|Bez podpisu|žádné cloudové/);
    const consent = render({ ...trial, state: 'consent' }, LUCIE_EMAIL);
    match(consent, /Chybí souhlas/);
    match(consent, /MailboxSettings.Read/);
    doesNotMatch(consent, /<a |<button|<form/);
});

void test('a successful empty read differs from a saved signature with one disabled default', () => {
    const snapshot = { ...loaded.snapshot!, replyAndForward: '' };
    const empty = render(
        { ...loaded, snapshot: { ...snapshot, newMessage: '', signatures: [] } },
        LUCIE_EMAIL,
    );
    match(empty, /Načteno/);
    match(empty, /žádné cloudové podpisy/);
    strictEqual(empty.match(/Bez podpisu/g)?.length, 2);
    doesNotMatch(empty, /<iframe|Náhled podpisu/);
    const saved = render({ ...loaded, snapshot }, LUCIE_EMAIL);
    match(saved, /Výchozí pro nové zprávy<\/dt><dd[^>]*>Úplný</);
    match(saved, /Výchozí pro odpovědi a přeposlání<\/dt><dd[^>]*>Bez podpisu</);
    match(saved, /Náhled podpisu Úplný/);
    doesNotMatch(saved, /žádné cloudové|<button|<form/);
});

void test('a saved PF loads only on expansion, independently of the signature name and trial', () => {
    const snapshot = loaded.snapshot!;
    const signature = { ...snapshot.signatures[0], name: 'Uložená kopie', preview: PF_HTML };
    const html = render(
        { ...loaded, snapshot: { ...snapshot, signatures: [signature] } },
        LUCIE_EMAIL,
    );
    match(html, /Náhled podpisu Uložená kopie/);
    match(html, /pouze firemní PF/);
    doesNotMatch(html, /<iframe|pf\.gif|Vyzkoušet/);
    const ordinary = {
        ...signature,
        name: 'MTZ podpis PF 2027',
        preview: '<span>PF HAGEMANN 2027</span>',
    };
    const alternate = render(
        { ...loaded, snapshot: { ...snapshot, signatures: [ordinary] } },
        LUCIE_EMAIL,
    );
    match(alternate, /<iframe.*img-src data:;/);
    doesNotMatch(alternate, /pf\.gif/);
});

void test('each signature has an isolated offline preview and escaped plain text, separate from the campaign', () => {
    const html = render(loaded);
    match(html, /Výchozí pro nové zprávy<\/dt><dd[^>]*>Úplný</);
    match(html, /Výchozí pro odpovědi a přeposlání<\/dt><dd[^>]*>Krátký</);
    match(html, /Náhled podpisu Úplný.*HTM · TXT · RTF/);
    match(html, /Náhled podpisu Krátký/);
    match(html, /&lt;p&gt;První&lt;\/p&gt;/);
    match(html, /&lt;p&gt;Druhý&lt;\/p&gt;/);
    match(html, /<pre[^>]*>&lt;img&gt;<\/pre>/);
    strictEqual(html.match(/<iframe[^>]+sandbox=""[^>]+referrerPolicy="no-referrer"/gi)?.length, 2);
    strictEqual(html.match(/default-src &#x27;none&#x27;; img-src data:;/g)?.length, 2);
    strictEqual(html.match(/&lt;body inert&gt;/g)?.length, 2);
    doesNotMatch(html, /<img|https?:|<a |<button|<input|<form|<select|zastaralá/);
});

void test('a failed refresh retains the last readable copy and labels it as stale', () => {
    const failed = render({ ...loaded, state: 'error', attemptedAt: '2026-12-17T11:00:00Z' });
    match(failed, /Načtení se nezdařilo/);
    match(failed, /Poslední pokus [^<]*12:00/);
    match(failed, /Poslední úspěšné načtení [^<]*10:31/);
    match(failed, /Kopie z [^<]*9:00/);
    match(failed, /kopie může být zastaralá/);
    match(failed, /Náhled podpisu Úplný/);
    doesNotMatch(render({ ...waiting, state: 'error' }), /zastaralá|Výchozí pro|<iframe/);
});

const mtz: RoamingStatus = {
    ...loaded,
    automatic: true,
    pfTrial: { state: 'ready' },
    snapshot: {
        ...loaded.snapshot!,
        digest: 'c'.repeat(64),
        newMessage: 'MTZ podpis',
        replyAndForward: 'MTZ podpis',
        signatures: [
            { name: 'MTZ podpis', formats: ['htm', 'txt'], preview: '<p>MTZ</p>', text: 'MTZ' },
        ],
    },
};

void test('the opt-in PF preview is closed and offline until explicitly opened for Lucie', () => {
    const markup = render(mtz, LUCIE_EMAIL);
    match(markup, /Vyzkoušet MTZ podpis PF 2027/);
    doesNotMatch(markup, /https?:|<button|Pouze ke čtení/);
    strictEqual(markup.match(/<iframe/g)?.length, 1);
    for (const address of [PILOT_EMAIL, FORMS_EMAIL, 'member@example.test']) {
        const other = render(mtz, address);
        match(other, /Pouze ke čtení/);
        doesNotMatch(other, /Vyzkoušet|MTZ podpis PF 2027|https?:|<button/);
    }
});

void test('the trial requires fresh valid defaults and a complete set when resuming', () => {
    const snapshot = mtz.snapshot!;
    const copy = { ...snapshot.signatures[0], name: 'MTZ podpis PF 2027' };
    const signatures = [
        ...snapshot.signatures,
        { ...copy, name: 'A' },
        { ...copy, name: 'B' },
        copy,
    ];
    match(render({ ...mtz, snapshot: { ...snapshot, signatures } }, LUCIE_EMAIL), /Vyzkoušet/);
    const blocked: RoamingStatus[] = [
        { ...mtz, pfTrial: undefined },
        { ...mtz, state: 'error' },
        { ...mtz, automatic: false },
        { ...mtz, detailDigest: 'a'.repeat(64) },
        { ...mtz, snapshot: { ...snapshot, digest: '' } },
        { ...mtz, snapshot: { ...snapshot, replyAndForward: '' } },
        { ...mtz, snapshot: { ...snapshot, newMessage: 'Jiný' } },
        { ...mtz, snapshot: { ...snapshot, signatures: [...snapshot.signatures, copy] } },
    ];
    for (const status of blocked)
        doesNotMatch(render(status, LUCIE_EMAIL), /Vyzkoušet|https?:|<button/);
});

void test('queued and finished trials cannot be submitted again and survive a pending detail read', () => {
    for (const state of ['queued', 'running', 'active', 'restored', 'error', 'conflict'] as const) {
        const pfTrial = { state, restoreAt: '2026-12-17T11:03:00Z', reason: '<code>' };
        const html = render({ ...mtz, pfTrial, detailDigest: mtz.snapshot!.digest }, LUCIE_EMAIL);
        match(html, /MTZ podpis PF 2027/);
        doesNotMatch(html, /Vyzkoušet|<button|<iframe|<code>/);
        if (state === 'active') match(html, /Plánovaný návrat .*12:03/);
        if (state === 'restored') match(html, /Obě výchozí volby jsou zpět/);
        if (state === 'error' || state === 'conflict') match(html, /&lt;code&gt;/);
    }
});

const ready = { state: 'ready', offline: true, endsAt: PF_END } as const;
const saved = {
    ...mtz.snapshot!,
    signatures: [
        ...mtz.snapshot!.signatures,
        { ...mtz.snapshot!.signatures[0], name: 'MTZ podpis PF 2027', preview: PF_HTML },
    ],
};
const campaign: RoamingStatus = { ...mtz, snapshot: saved, pfCampaign: ready };

void test('only Lucie has the opt-in campaign button, distinct from the trial and confirmation', () => {
    const markup = render(campaign, LUCIE_EMAIL);
    match(markup, /Nastavit PF jako výchozí/);
    match(markup, /nové zprávy, odpovědi a přeposlání/);
    match(markup, /10\. 1\. 2027 0:00 \(Praha\)/);
    match(markup, /při zavřeném Outlooku/);
    doesNotMatch(markup, /Vyzkoušet|Pouze ke čtení|Potvrdit změnu|pf\.gif|<dialog/);
    for (const address of [PILOT_EMAIL, FORMS_EMAIL, 'member@example.test']) {
        const other = render(campaign, address);
        match(other, /Pouze ke čtení/);
        doesNotMatch(other, /<button|Výchozí podpis pro/);
    }
});

void test('activation requires the fresh saved copy with a GIF and both original defaults', () => {
    const blocked: RoamingStatus[] = [
        { ...campaign, state: 'error' },
        { ...campaign, automatic: false },
        { ...campaign, detailDigest: saved.digest },
        { ...campaign, snapshot: mtz.snapshot },
        { ...campaign, snapshot: { ...saved, digest: '' } },
        { ...campaign, snapshot: { ...saved, newMessage: '' } },
        { ...campaign, snapshot: { ...saved, replyAndForward: 'Jiný' } },
        {
            ...campaign,
            snapshot: {
                ...saved,
                signatures: saved.signatures.map((s) => ({
                    ...s,
                    preview: '<p>PF HAGEMANN 2027</p>',
                })),
            },
        },
    ];
    for (const status of blocked) doesNotMatch(render(status, LUCIE_EMAIL), /Vyzkoušet|<button/);
});

void test('cancel and restore use a pinned baseline even when the preview cannot be loaded', () => {
    for (const state of ['queued', 'activating', 'active'] as const) {
        const pfCampaign = { ...ready, state, baseline: saved.digest, offline: false };
        const html = render({ ...waiting, pfCampaign }, LUCIE_EMAIL);
        match(html, state === 'queued' ? /Zrušit čekající požadavek/ : /Obnovit MTZ podpis nyní/);
        match(html, /až při dalším spuštění doplňku/);
        doesNotMatch(html, /Nastavit PF|Potvrdit změnu|cccccccc/);
        doesNotMatch(render({ ...waiting, pfCampaign }, PILOT_EMAIL), /<button/);
        doesNotMatch(
            render({ ...campaign, pfCampaign: { ...ready, state } }, LUCIE_EMAIL),
            /<button/,
        );
    }
});

void test('missing access, restoration and conflict are visible without enabling a new write', () => {
    for (const [state, reason, message] of [
        ['blocked', 'exchange', /výjimku v pravidle Exchange/],
        ['blocked', 'permission', /oprávnění měnit/],
        ['blocked', 'backup', /zálohu/],
        ['blocked', 'membership', /členství/],
        ['restoring', 'auth', /přihlášení Lucie/],
        ['restoring', 'retry', /pokus automaticky zopakuje/],
        ['error', 'manual', /ručně zkontrolujte/],
        ['restored', undefined, /znovu výchozí „MTZ podpis“/],
        ['conflict', undefined, /mezitím změnily/],
        ['cancelled', undefined, /byl zrušen/],
        ['ended', undefined, /Kampaň skončila/],
    ] as const) {
        const pfCampaign = { ...ready, state, reason, baseline: saved.digest };
        const html = render({ ...campaign, pfCampaign }, LUCIE_EMAIL);
        match(html, message);
        doesNotMatch(html, /Vyzkoušet|<button/);
    }
});

void test('Exchange propagation delays activation but allows submission and cancellation', () => {
    const exchangeAfter = '2026-12-17T15:15:00Z';
    const pfCampaign = { ...ready, exchangeAfter };
    const pending = { ...pfCampaign, state: 'queued' as const, baseline: saved.digest };
    const start = render({ ...campaign, pfCampaign }, LUCIE_EMAIL);
    const queued = render({ ...campaign, pfCampaign: pending }, LUCIE_EMAIL);
    for (const html of [start, queued]) match(html, /výjimku v Exchange.*17\. 12\. 2026 16:15/);
    match(start, /Nastavit PF jako výchozí/);
    match(queued, /Zrušit čekající požadavek/);
});

void test('restart must be authorized separately and requires a fresh snapshot', () => {
    for (const state of ['restored', 'cancelled'] as const) {
        const pfCampaign = { ...ready, state, canRestart: true };
        const html = render({ ...campaign, pfCampaign }, LUCIE_EMAIL);
        match(html, state === 'restored' ? /znovu výchozí/ : /byl zrušen/);
        match(html, /Nastavit PF jako výchozí/);
        doesNotMatch(html, /Potvrdit změnu/);
        doesNotMatch(render({ ...waiting, pfCampaign }, LUCIE_EMAIL), /<button/);
        doesNotMatch(render({ ...campaign, pfCampaign, state: 'error' }, LUCIE_EMAIL), /<button/);
    }
    const ended = { ...ready, state: 'ended' as const, canRestart: true };
    doesNotMatch(render({ ...campaign, pfCampaign: ended }, LUCIE_EMAIL), /<button/);
});
