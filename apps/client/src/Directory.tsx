import type { Account, Dashboard } from '@outlook-signature-manager/shared';
import { CloudOverview } from './RoamingSignatures.js';
import { prague } from './ui.js';

const states = {
    all: 'Všechny schránky',
    automatic: 'Automaticky',
    manual: 'Jen ručně',
    waiting: 'Čeká na potvrzení',
    unavailable: 'Nedostupné',
};

export type ActivityFilter = keyof typeof states;

export function activityState(account: Account): Exclude<ActivityFilter, 'all'> {
    if (!account.activity) return 'unavailable';
    if (account.activity.automaticAt) return 'automatic';
    if (account.activity.manualAt) return 'manual';
    return 'waiting';
}

interface ActivityOverviewProps {
    directory: NonNullable<Dashboard['directory']>;
    accounts: Account[];
    filter: ActivityFilter;
    select: (filter: ActivityFilter) => void;
}

export function ActivityOverview({ directory, accounts, filter, select }: ActivityOverviewProps) {
    const { syncedAt, stale, memberCount } = directory;
    const counts = { all: accounts.length, automatic: 0, manual: 0, waiting: 0, unavailable: 0 };
    for (const account of accounts) counts[activityState(account)]++;

    return (
        <section className="panel activity-overview" aria-labelledby="activity-heading">
            <div className="flex flex-wrap items-baseline justify-between gap-x-4 gap-y-1">
                <h2 id="activity-heading">Spuštění doplňku</h2>
                <p className="muted">
                    Podpisy HAGEMANN
                    {syncedAt &&
                        ` · Počet členů skupiny ${memberCount} · Synchronizováno ${prague(syncedAt)} (Praha)`}
                </p>
            </div>
            {(!syncedAt || stale) && (
                <p className="warning" role="status">
                    {syncedAt
                        ? 'Členství ve skupině se mohlo změnit. Zobrazujeme poslední známý seznam.'
                        : 'Seznam členů skupiny zatím není k dispozici. Zobrazené počty se týkají jen dostupných schránek.'}
                </p>
            )}
            {directory.backupsUnavailable && (
                <p className="warning" role="status">
                    Zálohy podpisů členů skupiny teď nelze načíst. Stav spuštění doplňku sledujeme
                    samostatně.
                </p>
            )}
            <div className="activity-filters" role="group" aria-label="Filtrovat podle spuštění">
                {(Object.keys(states) as ActivityFilter[]).map((state) => (
                    <button
                        type="button"
                        key={state}
                        aria-pressed={filter === state}
                        onClick={() => select(filter === state ? 'all' : state)}
                    >
                        <strong className="tabular-nums">{counts[state]}</strong>
                        <span>{states[state]}</span>
                    </button>
                ))}
            </div>
            <CloudOverview accounts={accounts} />
        </section>
    );
}

export function ActivityBadge({ account }: { account: Account }) {
    const state = activityState(account);
    return <span className={`status activity-${state}`}>{states[state]}</span>;
}

export function ActivityDetails({ account, managed }: { account: Account; managed?: boolean }) {
    const { activity } = account;
    return (
        <section className="mt-4 space-y-3 border-t border-slate-200 pt-4 text-sm">
            <div className="flex flex-wrap items-center gap-2">
                <h3 className="font-semibold">Spuštění doplňku</h3>
                <ActivityBadge account={account} />
            </div>
            {!activity ? (
                <p className="warning">Údaje o spuštění nelze načíst.</p>
            ) : (
                <>
                    <dl className="flex flex-wrap gap-x-10 gap-y-2">
                        <div>
                            <dt className="muted">Poslední automatické spuštění</dt>
                            <dd className="font-semibold tabular-nums">
                                {activity.automaticAt
                                    ? prague(activity.automaticAt)
                                    : 'Bez záznamu'}
                            </dd>
                        </div>
                        <div>
                            <dt className="muted">Poslední ruční spuštění</dt>
                            <dd className="font-semibold tabular-nums">
                                {activity.manualAt ? prague(activity.manualAt) : 'Bez záznamu'}
                            </dd>
                        </div>
                    </dl>
                    <p className="muted">
                        Zobrazujeme pražský čas posledního ověřeného spojení se službou.
                        {!account.directoryOnly &&
                            !managed &&
                            ' Samotné vložení podpisu ověřte v Outlooku.'}
                    </p>
                </>
            )}
            {account.directoryOnly && (
                <>
                    {managed ? (
                        <p className="notice">
                            Výchozí podpisy a stav obnovy najdete v části PF 2027 v Outlooku.
                            Doplněk sám PF nevkládá.
                        </p>
                    ) : account.roaming?.pfCampaign ? (
                        <p className="notice">
                            Výchozí podpis pro tuto schránku spravujete v části Cloudové podpisy v
                            Outlooku.
                            {account.backupUnavailable &&
                                ' Samostatná záloha pro doplněk je nedostupná.'}
                        </p>
                    ) : account.backupUnavailable ? (
                        <p className="warning">Zálohu podpisu této schránky teď nelze načíst.</p>
                    ) : (
                        <p className="notice">
                            {account.versions.length
                                ? 'Záloha čeká na kontrolu a je jen ke čtení. Původní podpis v Outlooku zůstává beze změny.'
                                : account.roaming
                                  ? 'Schránka je jen ke čtení. Doplněk do zpráv nevkládá podpis ani PF.'
                                  : 'Schránka je jen ke čtení. Přehled teď ukazuje pouze připojení. Zálohu pro schválení lze importovat samostatně.'}
                        </p>
                    )}
                    {activity && !activity.automaticAt && (
                        <p>
                            Ve firemní síti nebo přes VPN otevřete v Outlooku novou zprávu z této
                            schránky. E-mail neodesílejte. Přehled se aktualizuje každou minutu.
                            Chybějící záznam sám o sobě neznamená, že doplněk není nainstalovaný.
                        </p>
                    )}
                </>
            )}
        </section>
    );
}
