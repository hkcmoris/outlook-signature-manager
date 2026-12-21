/// <reference types="node" />
import { doesNotMatch, match, strictEqual } from 'node:assert/strict';
import { test } from 'node:test';
import { createElement } from 'react';
import { renderToStaticMarkup } from 'react-dom/server';
import {
    LUCIE_EMAIL,
    PF_END,
    type Account,
    type Dashboard,
} from '@outlook-signature-manager/shared';
import { ActivityDetails, ActivityOverview, activityState } from './Directory.js';
import { AccountList, History, Preview } from './Accounts.js';
import { assignmentBlock, CampaignBanner, CampaignManager } from './Campaign.js';
import { Status } from './ui.js';

const now = '2026-12-16T15:05:00Z';
const member: Account = {
    name: 'Synchronizovaná schránka',
    email: 'member@example.test',
    group: 'Podpisy HAGEMANN',
    directoryOnly: true,
    activity: { automaticAt: null, manualAt: null },
    versions: [],
    status: 'missing',
    verifiedId: null,
    baselineId: null,
    eligible: false,
    conflict: false,
};
const pilot: Account = {
    ...member,
    email: 'pilot@example.test',
    name: 'Pilot',
    group: 'Pilot',
    directoryOnly: false,
    activity: { automaticAt: now, manualAt: now },
    verifiedId: 'original',
    status: 'verified',
    eligible: true,
};
const manual: Account = {
    ...member,
    email: 'manual@example.test',
    activity: { automaticAt: null, manualAt: now },
};
const unavailable: Account = { ...member, email: 'offline@example.test', activity: null };
const accounts = [pilot, member, manual, unavailable];
const directory = { memberCount: 3, syncedAt: now, stale: false };

void test('the latest authenticated contacts distinguish automatic launch from manual only and missing data', () => {
    strictEqual(activityState(pilot), 'automatic');
    strictEqual(activityState(manual), 'manual');
    strictEqual(activityState(member), 'waiting');
    strictEqual(activityState(unavailable), 'unavailable');
    const render = (account: Account) =>
        renderToStaticMarkup(createElement(ActivityDetails, { account }));
    match(render(pilot), /16:05/);
    doesNotMatch(render(pilot), /jen ke čtení/);
    match(render(manual), /Jen ručně/);
    match(render(member), /Čeká na potvrzení/);
    match(render(member), /jen ke čtení/);
    match(render({ ...member, activity: pilot.activity }), /importovat samostatně/);
    doesNotMatch(render(member), /button|iframe|Importovat|Přiřadit PF/);
    match(render(unavailable), /Nedostupné/);
    doesNotMatch(render(unavailable), /Bez záznamu|Čeká na potvrzení/);
});

void test('all enabled directory members remain read-only without claiming connection-only reporting', () => {
    const render = (account: Account) =>
        renderToStaticMarkup(createElement(ActivityDetails, { account }));
    const enabled: Account = {
        ...member,
        email: LUCIE_EMAIL,
        roaming: { state: 'waiting', attemptedAt: null, syncedAt: null, snapshot: null },
    };
    const details = render(enabled);
    match(details, /jen ke čtení/);
    match(details, /nevkládá podpis ani PF/);
    doesNotMatch(details, /pouze připojení|importovat samostatně|<button/);
    match(render({ ...member, email: LUCIE_EMAIL }), /pouze připojení/);
    const other = render({ ...member, roaming: enabled.roaming });
    match(other, /nevkládá podpis ani PF/);
    doesNotMatch(other, /pouze připojení|importovat samostatně|<button/);
    const campaign = render({
        ...enabled,
        backupUnavailable: true,
        roaming: {
            ...enabled.roaming!,
            pfCampaign: { state: 'active', offline: true, endsAt: PF_END },
        },
    });
    match(campaign, /Cloudové podpisy v Outlooku/);
    match(campaign, /záloha pro doplněk je nedostupná/);
    doesNotMatch(campaign, /jen ke čtení/);
});

void test('cloud progress and list states count only enabled mailboxes independently of activation and approval', () => {
    const base = { automatic: true, attemptedAt: null, syncedAt: null, snapshot: null };
    const members: Account[] = [
        { ...member, roaming: { ...base, state: 'ok', detailDigest: 'a'.repeat(64) } },
        { ...manual, roaming: { ...base, state: 'waiting' } },
        { ...pilot, roaming: { ...base, state: 'error' } },
        { ...unavailable, roaming: { ...base, state: 'consent' } },
        { ...member, email: 'direct@example.test' },
    ];
    const overview = renderToStaticMarkup(
        createElement(ActivityOverview, {
            directory,
            accounts: members,
            filter: 'all',
            select: () => {},
        }),
    );
    match(overview, /Načteno 1 z 4/);
    match(overview, /Čeká 1/);
    match(overview, /Chybí souhlas 1/);
    match(overview, /Chyba 1/);
    const list = renderToStaticMarkup(
        createElement(AccountList, {
            accounts: members,
            selected: members[0],
            activityFilter: 'all',
            select: () => {},
        }),
    );
    match(list, /Outlook · Načteno<.*Čeká na potvrzení<.*Verze · Chybí/);
    match(list, /Outlook · Chyba<.*Automaticky<.*Verze · Ověřeno/);
    match(list, /Outlook · Chybí souhlas</);
    match(list, /Outlook · Čeká</);
    strictEqual(list.match(/class="cloud-state /g)?.length, 4);
    strictEqual(list.match(/option value="cloud-[a-z]+">Outlook · [^<]+ \(1\)/g)?.length, 4);
    doesNotMatch(list, /aaaa|iframe/);
});

void test('a directory backup has read-only history and a sanitized preview without PF', () => {
    const version = {
        id: 'v1',
        name: 'Podpis',
        source: 'web' as const,
        createdAt: now,
        verifiedAt: null,
        digest: 'test',
        newHtml: 'raw-new',
        replyHtml: 'raw-reply',
        newPreview: '<p>new-preview</p>',
        replyPreview: '<p>reply-preview</p>',
    };
    const account: Account = {
        ...member,
        activity: pilot.activity,
        status: 'pending',
        versions: [version],
    };
    const details = renderToStaticMarkup(createElement(ActivityDetails, { account }));
    match(details, /Automaticky/);
    match(details, /Záloha čeká na kontrolu a je jen ke čtení/);
    doesNotMatch(details, /importovat samostatně/);
    const history = renderToStaticMarkup(createElement(History, { account, open: () => {} }));
    match(history, /Verze 1 · Podpis/);
    match(history, /Outlook na webu/);
    match(history, /Neověřeno/);
    const preview = (newPreview: string | null) =>
        renderToStaticMarkup(
            createElement(Preview, {
                version: { ...version, newPreview },
                directoryOnly: account.directoryOnly,
                initialPF: true,
                allowPF: true,
            }),
        );
    const message = preview(version.newPreview);
    const reply = preview(null);
    match(message, /new-preview/);
    match(reply, /reply-preview/);
    for (const html of [message, reply]) {
        match(html, /Nová zpráva/);
        match(html, /Odpověď \/ přeposlání/);
        match(html, /<iframe sandbox=""/);
        doesNotMatch(html, /raw-|pf\.gif|role="switch"|Náhled s PF/);
    }
});

void test('summary counts include direct assignments and distinguish current, stale and missing group sync', () => {
    const render = (state: NonNullable<Dashboard['directory']>) =>
        renderToStaticMarkup(
            createElement(ActivityOverview, {
                accounts,
                directory: state,
                filter: 'automatic',
                select: () => {},
            }),
        );
    const summary = render(directory);
    match(summary, /členů skupiny 3/);
    match(summary, /16:05/);
    match(summary, />4<\/strong><span>Všechny schránky/);
    strictEqual(summary.match(/>1<\/strong>/g)?.length, 4);
    match(summary, /aria-pressed="true"[^>]*><strong[^>]*>1<\/strong><span>Automaticky/);
    doesNotMatch(summary, /poslední známý seznam/);
    match(render({ ...directory, stale: true }), /poslední známý seznam/);
    match(render({ ...directory, syncedAt: null }), /zatím není k dispozici/);
    match(
        render({ ...directory, backupsUnavailable: true }),
        /Zálohy podpisů členů skupiny teď nelze načíst/,
    );
});

void test('an unavailable archive is not counted as missing, even after an automatic launch', () => {
    const account = { ...member, activity: pilot.activity, backupUnavailable: true };
    const list = renderToStaticMarkup(
        createElement(AccountList, {
            accounts: [account],
            selected: account,
            select: () => {},
            activityFilter: 'automatic',
        }),
    );
    match(list, /Automaticky/);
    match(list, /Nedostupná \(1\)/);
    match(list, /Chybí \(0\)/);
    match(list, /Záloha · Nedostupná/);
    match(renderToStaticMarkup(createElement(Status, { account })), /Nedostupná/);
    const details = renderToStaticMarkup(createElement(ActivityDetails, { account }));
    match(details, /Zálohu podpisu této schránky teď nelze načíst/);
    doesNotMatch(details, /Chybí|importovat samostatně/);
});

void test('filtering by launch shows the matching mailbox and retains its separate signature status', () => {
    const list = renderToStaticMarkup(
        createElement(AccountList, {
            accounts,
            selected: manual,
            select: () => {},
            activityFilter: 'manual',
        }),
    );
    match(list, /1 z 4/);
    match(list, /manual@example.test/);
    match(list, /Jen ručně/);
    match(list, /Záloha · Chybí/);
    doesNotMatch(list, /pilot@example.test|offline@example.test|member@example.test/);
});

void test('directory accounts cannot be targeted through the campaign even with stale eligibility', () => {
    const monitored = { ...member, status: 'verified' as const, eligible: true };
    const data: Dashboard = {
        accounts: [
            monitored,
            pilot,
            { ...member, email: 'same-group@example.test', group: 'Pilot' },
        ],
        mode: 'pilot',
        directory,
        revision: 1,
        campaign: { active: true, endedAt: null, endsAt: PF_END, exchangeCleared: true },
    };
    match(assignmentBlock(monitored, data), /sledování/);
    const manager = renderToStaticMarkup(
        createElement(CampaignManager, { data, busy: false, apply: () => {} }),
    );
    doesNotMatch(manager, /Podpisy HAGEMANN|Synchronizovaná schránka/);
    match(manager, /Přiřadit PF \(1\)/);
    match(
        renderToStaticMarkup(createElement(CampaignBanner, { data, manage: () => {} })),
        /Přiřazeno 0 z 1/,
    );
});
