/// <reference types="node" />
import { deepStrictEqual, doesNotMatch, match, rejects, strictEqual } from 'node:assert/strict';
import { test } from 'node:test';
import { createElement } from 'react';
import { renderToStaticMarkup } from 'react-dom/server';
import {
    PILOT_EMAIL,
    PF_END,
    PF_HTML,
    PF_URL,
    PF_SK_URL,
    type Dashboard,
    type GroupPfDashboard,
    type GroupPfRow,
    type RoamingSnapshot,
} from '@outlook-signature-manager/shared';
import { GroupPf } from './GroupPf.js';
import { assignmentBlock, CampaignBanner, CampaignManager, managedInOutlook } from './Campaign.js';
import { PreviewPairs, canReview } from './GroupPfPreview.js';
import { groupCommand, rowId } from './groupPfActions.js';
import { requestGroupPfPreview, type Session } from './adminAuth.js';

const row: GroupPfRow = {
    email: 'eva@example.test',
    name: 'Eva',
    digest: 'a'.repeat(64),
    variant: 'cz',
    approved: false,
    verified: false,
    connected: false,
    member: true,
    selected: false,
    manualStop: false,
    exchange: 'none',
    state: 'review',
};
const double: GroupPfRow = {
    ...row,
    email: 'iva@example.test',
    name: 'Iva',
    digest: 'b'.repeat(64),
};
const group: GroupPfDashboard = {
    revision: 12,
    endsAt: PF_END,
    enabled: false,
    ended: false,
    stale: false,
    rows: [row, double],
};
const original: RoamingSnapshot = {
    digest: row.digest!,
    createdAt: '2026-12-17T11:00:00Z',
    newMessage: 'Osobní',
    replyAndForward: '',
    signatures: [
        { name: 'Osobní', formats: ['htm', 'txt', 'rtf'], preview: '<p>Text</p>', text: 'Text' },
    ],
};
const planned: RoamingSnapshot = {
    ...original,
    newMessage: 'Osobní PF',
    signatures: [
        {
            ...original.signatures[0],
            formats: ['htm', 'txt'],
            name: 'Osobní PF',
            preview: original.signatures[0].preview + PF_HTML,
        },
    ],
};

void test('rendering the overview never fetches signatures or runs operations', () => {
    const dashboard = {
        ...group,
        rows: [row, { ...double, member: false, state: 'restoring' as const }],
    };
    const markup = renderToStaticMarkup(
        createElement(GroupPf, {
            group: dashboard,
            accounts: [],
            busy: false,
            submit() {
                throw new Error('rendering changed data');
            },
        }),
    );
    match(markup, /PF 2027 v Outlooku/);
    match(markup, /Vyžaduje zásah 1/);
    doesNotMatch(markup, /iframe|\.gif|example\.test|aaaaaa/);
});

void test('confirmation pins group revision and every reviewed digest without carrying signature data', () => {
    const rows = group.rows;
    const reviewed = new Set([rowId(row)]);
    for (const operation of ['approve', 'verify'] as const) {
        strictEqual(groupCommand(group, operation, rows, reviewed), null);
        deepStrictEqual(groupCommand(group, operation, rows, new Set(rows.map(rowId))), {
            action: 'group-pf',
            operation,
            revision: 12,
            targets: rows.map(({ email, digest }) => ({ email, digest })),
        });
        strictEqual(
            groupCommand(group, operation, [{ ...row, digest: double.digest }], reviewed),
            null,
        );
        strictEqual(groupCommand(group, operation, [{ ...row, variant: 'sk' }], reviewed), null);
        strictEqual(groupCommand(group, operation, [{ ...row, state: 'pilot' }], reviewed), null);
        strictEqual(groupCommand(group, operation, [{ ...row, member: false }], reviewed), null);
    }
    strictEqual(groupCommand(group, 'start', [row], reviewed), null);
    strictEqual(groupCommand(group, 'prepare', [{ ...row, approved: true }], reviewed), null);
    const approved = { ...row, approved: true, verified: true };
    strictEqual(groupCommand(group, 'prepare', [approved], reviewed)?.operation, 'prepare');
    strictEqual(groupCommand(group, 'start', [approved], reviewed)?.operation, 'start');
    strictEqual(groupCommand(group, 'start', [{ ...approved, manualStop: true }], reviewed), null);
});

void test('whole group separates automatic enrollment, manual restoration and disconnected member cleanup', () => {
    const set = new Set<string>();
    const stale = { ...group, stale: true };
    const approved = { ...row, approved: true, verified: true };
    deepStrictEqual(groupCommand(group, 'start-group', [approved], set)?.targets, []);
    strictEqual(groupCommand(stale, 'start-group', [], set), null);
    strictEqual(groupCommand(stale, 'start', [approved], set), null);
    strictEqual(groupCommand({ ...group, ended: true }, 'start', [approved], set), null);
    strictEqual(groupCommand(stale, 'stop', [approved], set)?.operation, 'stop');
    strictEqual(
        groupCommand(group, 'disconnect', [{ ...approved, member: false, manualStop: true }], set)
            ?.operation,
        'disconnect',
    );
    deepStrictEqual(groupCommand(stale, 'stop-group', [approved], set)?.targets, []);
    strictEqual(groupCommand({ ...group, ended: true }, 'stop-group', [], set), null);
});

void test('Ondřej requires a separate check and a prepared OM copy', () => {
    const pilot = { ...row, email: PILOT_EMAIL, approved: true, verified: true };
    const set = new Set([rowId(pilot), rowId(double)]);
    strictEqual(groupCommand(group, 'start', [pilot], set), null);
    const prepared = { ...pilot, state: 'prepared' as const };
    strictEqual(groupCommand(group, 'start', [prepared], new Set()), null);
    strictEqual(groupCommand(group, 'start', [prepared], set), null);
    set.add(rowId(prepared));
    strictEqual(
        groupCommand(
            group,
            'start',
            [prepared, { ...double, approved: true, verified: true }],
            set,
        ),
        null,
    );
    strictEqual(groupCommand(group, 'start', [prepared], set)?.operation, 'start');
    strictEqual(canReview(pilot, { original, planned }), false);
    strictEqual(
        canReview(pilot, {
            original: {
                ...original,
                newMessage: 'OM',
                replyAndForward: 'OM',
                signatures: [{ ...original.signatures[0], name: 'OM' }],
            },
            planned: {
                ...planned,
                newMessage: 'OM PF 2027',
                replyAndForward: 'OM PF 2027',
                signatures: [{ ...planned.signatures[0], name: 'OM PF 2027' }],
            },
        }),
        true,
    );
});

void test('comparison keeps a disabled default and permits only the selected PF image in sandboxed previews', () => {
    strictEqual(canReview(row, { original, planned }), true);
    strictEqual(
        canReview(row, { original, planned: { ...planned, digest: double.digest! } }),
        false,
    );
    strictEqual(canReview(row, { original, planned: null }), false);
    strictEqual(
        canReview(row, { original, planned: { ...planned, replyAndForward: planned.newMessage } }),
        false,
    );
    const sk = {
        ...planned,
        signatures: [
            {
                ...planned.signatures[0],
                preview: planned.signatures[0].preview.replace(PF_URL, PF_SK_URL),
            },
        ],
    };
    strictEqual(canReview({ ...row, variant: 'sk' }, { original, planned: sk }), true);
    strictEqual(canReview(row, { original, planned: sk }), false);
    strictEqual(
        canReview(row, {
            original,
            planned: {
                ...planned,
                signatures: [{ ...planned.signatures[0], preview: PF_HTML + PF_HTML }],
            },
        }),
        false,
    );
    const markup = renderToStaticMarkup(createElement(PreviewPairs, { original, planned: sk }));
    match(markup, /Odpovědi a přeposílání/);
    match(markup, /HTML · Prostý text · RTF/);
    match(markup, /Původní podpis včetně RTF zůstane beze změny/);
    match(markup, /Obrázek PF se zobrazí jen v HTML/);
    strictEqual(markup.match(/Bez podpisu/g)?.length, 2);
    strictEqual(markup.match(/sandbox=""/g)?.length, 2);
    strictEqual(markup.match(/referrerPolicy="no-referrer"/gi)?.length, 2);
    match(markup, /img-src data: https:\/\/hagemann.cz\/pf\/sk\.gif;/);
    doesNotMatch(markup, /\/pf\/pf\.gif/);
});

function comparison(showDraft: boolean) {
    return {
        row,
        showDraft,
        setShowDraft: () => {
            throw new Error('Viewing changed the comparison');
        },
        onReviewed: () => {
            throw new Error('Viewing approved the signature');
        },
    };
}

void test('a transparent logo is a separate sandboxed comparison without PF or approval actions', () => {
    const logoDraft = {
        newMessage: '<p>Návrhový text</p><img src="data:image/png;base64,AAAA">',
        replyAndForward: '<p>Ignored disabled choice</p>',
    };
    const result = { original, planned, logoDraft };
    const render = (show: boolean) =>
        renderToStaticMarkup(
            createElement(PreviewPairs, { ...result, controls: comparison(show) }),
        );
    const campaign = render(false);
    match(campaign, /aria-pressed="true">PF 2027/);
    match(campaign, /aria-pressed="false">Návrh s průhledným logem/);
    match(campaign, /Potvrdit kontrolu a vybrat/);
    match(campaign, /\/pf\/pf\.gif/);
    doesNotMatch(campaign, /Návrhový text|Ignored disabled choice|bg-blue-100/);
    const draft = render(true);
    match(draft, /aria-pressed="false">PF 2027/);
    match(draft, /aria-pressed="true">Návrh s průhledným logem/);
    match(draft, /Pouze návrh mimo kampaň/);
    match(draft, /Původní podpis · Osobní/);
    match(draft, /Návrhový text/);
    match(draft, /data:image\/png;base64,AAAA/);
    strictEqual(draft.match(/Bez podpisu/g)?.length, 2);
    strictEqual(draft.match(/bg-blue-100/g)?.length, 2);
    strictEqual(draft.match(/sandbox=""/g)?.length, 2);
    strictEqual(draft.match(/referrerPolicy="no-referrer"/gi)?.length, 2);
    strictEqual(draft.match(/img-src data:;/g)?.length, 2);
    doesNotMatch(
        draft,
        /Ignored disabled choice|Potvrdit kontrolu|Během kampaně|\/pf\/|Obrázek PF/,
    );
    strictEqual(render(false), campaign);
    strictEqual(canReview(row, result), true);
});

void test('a logo draft respects distinct, identical and unavailable default signatures', () => {
    const controls = comparison(true);
    const reply = { ...original.signatures[0], name: 'Stručný', preview: '<p>Odpověď</p>' };
    const source = {
        ...original,
        replyAndForward: reply.name,
        signatures: [...original.signatures, reply],
    };
    const logoDraft = { newMessage: '<p>Delší návrh</p>', replyAndForward: '<p>Kratší návrh</p>' };
    const separate = renderToStaticMarkup(
        createElement(PreviewPairs, {
            original: source,
            planned: null,
            logoDraft,
            controls,
        }),
    );
    strictEqual(separate.match(/sandbox=""/g)?.length, 4);
    match(separate, /Nové zprávy.*Delší návrh.*Odpovědi a přeposílání.*Kratší návrh/);
    const partial = renderToStaticMarkup(
        createElement(PreviewPairs, {
            original: source,
            planned: null,
            logoDraft: { replyAndForward: logoDraft.replyAndForward },
            controls,
        }),
    );
    strictEqual(partial.match(/sandbox=""/g)?.length, 3);
    match(partial, /Pro tento podpis není návrh loga k dispozici/);
    match(partial, /Kratší návrh/);
    const identical = renderToStaticMarkup(
        createElement(PreviewPairs, {
            original: { ...original, replyAndForward: original.newMessage },
            planned: null,
            logoDraft: { ...logoDraft, replyAndForward: logoDraft.newMessage },
            controls,
        }),
    );
    match(identical, /Nové zprávy, odpovědi a přeposílání/);
    strictEqual(identical.match(/sandbox=""/g)?.length, 2);
    for (const unavailable of [
        undefined,
        {},
        { replyAndForward: '<p>Disabled</p>' },
        { newMessage: PF_HTML },
    ]) {
        const pf = renderToStaticMarkup(
            createElement(PreviewPairs, {
                original,
                planned,
                logoDraft: unavailable,
                controls: comparison(false),
            }),
        );
        doesNotMatch(pf, /Návrh s průhledným logem|aria-pressed/);
        match(pf, /Potvrdit kontrolu a vybrat/);
    }
});

void test('group comparison uses a pinned header, discards mismatched responses and locks on 401', async () => {
    const digest = original.digest;
    const signal = new AbortController().signal;
    const request = await requestGroupPfPreview(digest, signal, undefined, (path, options) => {
        strictEqual(path, '/api/v1/dashboard');
        strictEqual(new Headers(options?.headers).get('X-Signature-Admin'), '1;group-pf=' + digest);
        strictEqual(options?.credentials, 'same-origin');
        strictEqual(options?.cache, 'no-store');
        strictEqual(options?.redirect, 'error');
        return Promise.resolve(Response.json({ original, planned }));
    });
    deepStrictEqual(request, { original, planned });
    await rejects(
        requestGroupPfPreview(digest, signal, undefined, () =>
            Promise.resolve(
                Response.json({ original, planned: { ...planned, digest: double.digest } }),
            ),
        ),
        /Unexpected/,
    );
    await rejects(
        requestGroupPfPreview(digest, signal, undefined, () =>
            Promise.resolve(
                Response.json({ original: { ...original, digest: double.digest }, planned }),
            ),
        ),
        /Unexpected/,
    );
    let expired: Session | undefined;
    await rejects(
        requestGroupPfPreview(
            digest,
            signal,
            (next) => {
                expired = next;
            },
            () => Promise.resolve(new Response(null, { status: 401 })),
        ),
    );
    deepStrictEqual(expired, { authenticated: false, reason: 'expired' });
});

void test('the migrated OM stays out of add-in assignment and restoration after the campaign', () => {
    const pilot = {
        email: PILOT_EMAIL,
        name: 'Původní OM',
        group: 'Pilot',
        versions: [],
        verifiedId: '3',
        baselineId: '3',
        status: 'verified' as const,
        eligible: true,
        conflict: false,
    };
    const data: Dashboard = {
        mode: 'pilot',
        revision: 32,
        accounts: [
            pilot,
            { ...pilot, email: 'forms@example.test', name: 'Formuláře', baselineId: null },
        ],
        campaign: { active: true, endedAt: null, endsAt: PF_END, exchangeCleared: true },
        groupPf: {
            ...group,
            rows: [{ ...row, email: PILOT_EMAIL, state: 'restored', migrated: true }],
        },
    };
    strictEqual(managedInOutlook(pilot, data), true);
    strictEqual(managedInOutlook(pilot, { ...data, groupPf: undefined }), false);
    match(assignmentBlock(pilot, data), /PF 2027 v Outlooku/);
    const manager = renderToStaticMarkup(
        createElement(CampaignManager, { data, busy: false, apply: () => {} }),
    );
    doesNotMatch(manager, /Původní OM/);
    match(manager, /Formuláře/);
    match(manager, /Obnovit podpisy \(0\)/);
    match(
        renderToStaticMarkup(createElement(CampaignBanner, { data, manage: () => {} })),
        /Přiřazeno 0 z 1/,
    );
});
