/// <reference types="node" />
import { doesNotMatch, match, strictEqual } from 'node:assert/strict';
import { test } from 'node:test';
import { createElement } from 'react';
import { renderToStaticMarkup } from 'react-dom/server';
import { PF_END, PF_URL, type Account, type Dashboard } from '@outlook-signature-manager/shared';
import { ActivationDetails } from './Accounts.js';
import { assignmentBlock, CampaignManager } from './Campaign.js';

const mailbox: Account = {
    email: 'test@example.test',
    name: 'Test',
    group: 'Web',
    versions: [
        {
            id: 'empty',
            name: 'Bez podpisu',
            source: 'new-outlook',
            createdAt: '2026-12-16T14:00:00Z',
            verifiedAt: '2026-12-16T15:00:00Z',
            newHtml: null,
            replyHtml: null,
            newPreview: null,
            replyPreview: null,
            digest: 'test',
        },
    ],
    verifiedId: 'empty',
    baselineId: null,
    status: 'verified',
    eligible: false,
    conflict: false,
    activation: null,
};

function details(changes: Partial<Account> = {}, active = true) {
    return renderToStaticMarkup(
        createElement(ActivationDetails, {
            account: { ...mailbox, ...changes },
            active,
            busy: false,
            refresh: () => {},
        }),
    );
}

void test('activation details distinguish manual, automatic and unavailable counters', () => {
    const manual = details({ activation: { automatic: 0, manual: 3 } });
    match(manual, /zatím nezaznamenal automatické spuštění/);
    match(manual, /Automaticky<\/dt><dd[^>]*>0</);
    match(manual, /Ručně<\/dt><dd[^>]*>3</);
    match(manual, /bez příjemců/);
    match(manual, /neodesílejte/);
    match(
        details({ activation: { automatic: 1, manual: 0 } }),
        /Server zaznamenal automatické spuštění/,
    );
    const unavailable = details();
    match(unavailable, /dočasně nedostupné/);
    doesNotMatch(unavailable, /nezaznamenal|<dd/);
});

void test('only verified empty settings show a PF-only preview during the campaign', () => {
    const waiting = details();
    match(waiting, /Nový Outlook · Ověřeno/);
    match(waiting, /PF zatím není přiřazené/);
    match(waiting, /<iframe sandbox=""[^>]*referrerPolicy="no-referrer"/i);
    strictEqual(waiting.split(PF_URL).length, 2);
    match(details({ baselineId: 'empty' }), /přiřazený pouze obrázek PF/);
    const ended = details({}, false);
    match(ended, /Kampaň skončila/);
    doesNotMatch(ended, /iframe/);
    const pending = details({ status: 'pending', verifiedId: null });
    match(pending, /nevkládá podpis ani PF/);
    doesNotMatch(pending, /iframe/);
});

void test('PF-only account and group depend on their own approval, independent of counters', () => {
    const data: Dashboard = {
        accounts: [mailbox],
        mode: 'pilot',
        revision: 1,
        campaign: { active: true, endedAt: null, endsAt: PF_END, exchangeCleared: true },
    };
    function group(account: Account) {
        return renderToStaticMarkup(
            createElement(CampaignManager, {
                data: { ...data, accounts: [account] },
                busy: false,
                apply: () => {},
            }),
        );
    }
    match(group(mailbox), /Čeká na ověření doplňku a pravidla Exchange/);
    strictEqual(group(mailbox).match(/<button[^>]*disabled/g)?.length, 2);
    const ready = { ...mailbox, eligible: true };
    strictEqual(assignmentBlock(ready, data), '');
    match(group(ready), /Přiřadit PF \(1\)/);
    const assigned = { ...mailbox, baselineId: 'empty' };
    match(assignmentBlock(assigned, data), /už přiřazené/);
    match(group(assigned), /Obnovit podpisy \(1\)/);
    data.campaign.active = false;
    match(assignmentBlock(ready, data), /Kampaň skončila/);
});
