import { useState } from 'react';
import { PILOT_EMAIL, type Account, type Dashboard } from '@outlook-signature-manager/shared';
import { Icon, prague } from './ui.js';

export function managedInOutlook(account: Account, data: Dashboard): boolean {
    const row = data.groupPf?.rows.find((item) => item.email === account.email);
    return !!row && (row.migrated === true || (!!account.directoryOnly && row.state !== 'pilot'));
}

function addinAccounts(data: Dashboard) {
    return data.accounts.filter(
        (account) => !account.directoryOnly && !managedInOutlook(account, data),
    );
}

export function CampaignBanner({ data, manage }: { data: Dashboard; manage: () => void }) {
    const { campaign } = data;
    const accounts = addinAccounts(data);
    const assigned = accounts.filter((account) => account.baselineId).length;
    const blocked =
        data.mode === 'pilot' &&
        !campaign.exchangeCleared &&
        !accounts.some((a) => a.activation !== undefined && (a.eligible || a.baselineId));

    return (
        <section className="campaign flex flex-wrap items-center gap-x-8 gap-y-4">
            <div className="flex items-center gap-3">
                <Icon name="star" />
                <h2>{data.groupPf ? 'PF 2027 v doplňku' : 'PF 2027'}</h2>
                <span className="phase">
                    {!campaign.active
                        ? 'Ukončeno'
                        : blocked
                          ? 'Pozastaveno'
                          : assigned
                            ? 'Aktivní'
                            : 'Připraveno'}
                </span>
            </div>
            <div className="flex flex-wrap gap-x-6 gap-y-2 text-sm">
                <span>
                    <Icon name="calendar" />
                    {campaign.active ? 'Do' : 'Konec'} {prague(campaign.endedAt ?? campaign.endsAt)}{' '}
                    (Praha)
                </span>
                <span>
                    <Icon name="people" />
                    {campaign.active ? 'Přiřazeno' : 'Čeká na vyřešení'} {assigned} z{' '}
                    {accounts.length}
                    {data.directory && ' spravovaných schránek'}
                </span>
            </div>
            <button type="button" className="secondary sm:ml-auto" onClick={manage}>
                <Icon name="settings" />
                {data.groupPf ? 'Správa doplňku' : 'Správa kampaně'}
            </button>
        </section>
    );
}

export function assignmentBlock(account: Account, data: Dashboard): string {
    if (managedInOutlook(account, data))
        return 'Výchozí podpis spravujete v části PF 2027 v Outlooku.';
    if (account.directoryOnly)
        return account.versions.length || account.roaming
            ? 'Doplněk pro tuto schránku PF nevkládá.'
            : 'Pouze sledování spuštění doplňku.';
    if (!data.campaign.active) return 'Kampaň skončila.';
    if (account.conflict) return 'Nejdřív vyřešte konflikt verzí.';
    if (account.baselineId) return 'PF je už přiřazené.';
    if (data.mode === 'demo' && account.email === PILOT_EMAIL)
        return 'Pilotní účet je v ukázce uzamčený.';
    if (account.status !== 'verified') return 'Chybí ověřená záloha aktuální verze.';
    if (account.activation !== undefined)
        return account.eligible ? '' : 'Čeká na ověření doplňku a pravidla Exchange.';
    if (data.mode === 'pilot' && !data.campaign.exchangeCleared)
        return 'Čeká se na kontrolu pravidla Exchange.';
    if (!account.eligible) return 'Účet nelze do kampaně zařadit.';
    return '';
}

interface CampaignManagerProps {
    data: Dashboard;
    busy: boolean;
    apply: (command: string, group?: string) => void;
}

export function CampaignManager({ data, busy, apply }: CampaignManagerProps) {
    const accounts = addinAccounts(data);
    const groups = [...new Set(accounts.map((account) => account.group))];
    const [group, setGroup] = useState(groups[0]);
    const [ending, setEnding] = useState(false);
    const members = accounts.filter((account) => account.group === group);
    const assignable = members.filter((account) => !assignmentBlock(account, data)).length;
    const restorable = members.filter((account) => account.baselineId && !account.conflict).length;
    const { active, endedAt, endsAt } = data.campaign;

    return (
        <fieldset className="space-y-5" disabled={busy}>
            <p>
                {active ? 'Automatický konec' : 'Ukončeno'} {prague(endedAt ?? endsAt)} (Praha).
                Kampaň zahrnuje interní i externí příjemce.
            </p>
            {data.mode === 'demo' ? (
                <p className="notice">
                    Ukázkové účty slouží jen k místnímu testování. Pilotní účet je uzamčený.
                </p>
            ) : (
                !data.campaign.exchangeCleared &&
                members.some((account) => account.email === PILOT_EMAIL) && (
                    <p className="warning">
                        Před spuštěním ověřte, že pravidlo Exchange „HAGEMANN PF 2027 - temporary“
                        pro pilotní účet PF nepřidává.
                    </p>
                )
            )}
            <label>
                Skupina
                <select value={group} onChange={(event) => setGroup(event.target.value)}>
                    {groups.map((text) => (
                        <option key={text}>{text}</option>
                    ))}
                </select>
            </label>
            <ul className="divide-y divide-slate-200">
                {members.map((account) => (
                    <li key={account.email} className="flex flex-wrap justify-between gap-1 py-2">
                        <strong>{account.name}</strong>
                        <span className="muted">
                            {assignmentBlock(account, data) || 'Lze přiřadit'}
                        </span>
                    </li>
                ))}
            </ul>
            {active && (
                <div className="flex flex-wrap gap-2">
                    <button
                        className="primary"
                        type="button"
                        disabled={!assignable}
                        onClick={() => apply('assign', group)}
                    >
                        Přiřadit PF ({assignable})
                    </button>
                    <button
                        className="secondary"
                        type="button"
                        disabled={!restorable}
                        onClick={() => apply('restore', group)}
                    >
                        Obnovit podpisy ({restorable})
                    </button>
                </div>
            )}
            {active && (
                <div className="space-y-3 border-t border-slate-200 pt-4">
                    {data.groupPf && !data.groupPf.ended && (
                        <p className="warning">
                            Ukončením celé kampaně zastavíte i skupinové PF v Outlooku.
                        </p>
                    )}
                    <p className="muted">
                        Ukončení zastaví PF pro všechny skupiny a obnoví jejich podpisy. Konflikty
                        verzí vyřešíte u jednotlivých účtů.
                    </p>
                    {ending ? (
                        <div className="flex flex-wrap gap-2">
                            <button className="danger" type="button" onClick={() => apply('end')}>
                                Potvrdit trvalé ukončení
                            </button>
                            <button
                                className="secondary"
                                type="button"
                                onClick={() => setEnding(false)}
                            >
                                Zrušit
                            </button>
                        </div>
                    ) : (
                        <button className="danger" type="button" onClick={() => setEnding(true)}>
                            Ukončit celou kampaň
                        </button>
                    )}
                </div>
            )}
        </fieldset>
    );
}
