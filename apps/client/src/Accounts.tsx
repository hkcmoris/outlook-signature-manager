import { useState } from 'react';
import {
    PF_HTML,
    type Account,
    type Mode,
    type SignatureVersion,
} from '@outlook-signature-manager/shared';
import { backupState, Icon, prague, sources, Status, statuses } from './ui.js';
import { ActivityBadge, activityState, type ActivityFilter } from './Directory.js';
import { cloudStates, CloudStatus } from './RoamingSignatures.js';

interface AccountListProps {
    accounts: Account[];
    selected: Account;
    select: (account: Account) => void;
    activityFilter?: ActivityFilter;
}

export function AccountList({ accounts, selected, select, activityFilter }: AccountListProps) {
    const [query, setQuery] = useState('');
    const [filter, setFilter] = useState('');
    const subset =
        activityFilter && activityFilter !== 'all'
            ? accounts.filter((account) => activityState(account) === activityFilter)
            : accounts;
    const filtered = subset.filter((account) => {
        const text = [account.name, account.email, account.group].join(' ').toLowerCase();
        const matches = filter.startsWith('cloud-')
            ? filter === 'cloud-' + account.roaming?.state
            : filter === 'conflict'
              ? account.conflict
              : !filter || backupState(account) === filter;
        return matches && text.includes(query.trim().toLowerCase());
    });

    return (
        <aside className="panel directory">
            <div className="space-y-4 p-5">
                <div className="flex flex-wrap items-center justify-between gap-2">
                    <h2>
                        Schránky{' '}
                        <span className="muted">
                            {filtered.length === accounts.length
                                ? accounts.length
                                : filtered.length + ' z ' + accounts.length}
                        </span>
                    </h2>
                    <select
                        className="status-filter"
                        aria-label="Stav podpisu"
                        value={filter}
                        onChange={(event) => setFilter(event.target.value)}
                    >
                        <option value="">
                            {activityFilter ? 'Stav podpisu' : 'Všechny stavy'}
                        </option>
                        {Object.entries(statuses).map(([key, text]) => {
                            const count = subset.filter((a) => backupState(a) === key).length;
                            if (key === 'unavailable' && !count && filter !== key) return null;
                            return (
                                <option key={key} value={key}>
                                    {text} ({count})
                                </option>
                            );
                        })}
                        {(filter === 'conflict' || subset.some((a) => a.conflict)) && (
                            <option value="conflict">Konflikt</option>
                        )}
                        {(filter.startsWith('cloud-') || subset.some((a) => a.roaming)) && (
                            <optgroup label="Cloudové podpisy">
                                {Object.entries(cloudStates).map(([state, { short }]) => (
                                    <option key={state} value={'cloud-' + state}>
                                        Outlook · {short} (
                                        {subset.filter((a) => a.roaming?.state === state).length})
                                    </option>
                                ))}
                            </optgroup>
                        )}
                    </select>
                </div>
                <label className="search">
                    <Icon name="search" />
                    <input
                        type="search"
                        aria-label="Hledat účet"
                        placeholder="Jméno, e-mail nebo skupina"
                        value={query}
                        onChange={(event) => setQuery(event.target.value)}
                    />
                </label>
            </div>
            {!filtered.includes(selected) && filtered.length > 0 && (
                <p className="muted px-5 pb-3">Vybraná schránka je mimo filtr.</p>
            )}
            <div className="roster">
                {filtered.map((account) => (
                    <button
                        type="button"
                        className={activityFilter ? 'employee tracked' : 'employee'}
                        key={account.email}
                        title={account.name + ' · ' + account.email}
                        onClick={() => select(account)}
                        aria-pressed={account.email === selected.email}
                    >
                        {!activityFilter && (
                            <span className="avatar" aria-hidden="true">
                                {account.name
                                    .split(' ')
                                    .map((word) => word[0])
                                    .slice(0, 2)}
                            </span>
                        )}
                        <span className="min-w-0">
                            <strong className="block truncate">{account.name}</strong>
                            <span className="muted block truncate">{account.email}</span>
                            {account.roaming && <CloudStatus roaming={account.roaming} />}
                        </span>
                        {activityFilter ? (
                            <span className="activity-labels">
                                <ActivityBadge account={account} />
                                <span className="muted">
                                    {account.roaming ? 'Verze' : 'Záloha'} ·{' '}
                                    {account.conflict ? 'Konflikt' : statuses[backupState(account)]}
                                </span>
                            </span>
                        ) : (
                            <Status account={account} />
                        )}
                    </button>
                ))}
                {!filtered.length && <p className="muted px-5 py-8">Nenalezen žádný účet.</p>}
            </div>
        </aside>
    );
}

interface ActivationDetailsProps {
    account: Account;
    active: boolean;
    busy: boolean;
    refresh: () => void;
}

export function ActivationDetails({ account, active, busy, refresh }: ActivationDetailsProps) {
    const { activation, verifiedId, baselineId, versions } = account;
    if (activation === undefined) return null;
    const version = versions.find((item) => item.id === verifiedId);
    const verifiedAt = version?.verifiedAt;
    const verifiedEmpty =
        account.status === 'verified' &&
        verifiedAt &&
        version.newHtml === null &&
        version.replyHtml === null &&
        version.newPreview === null &&
        version.replyPreview === null;

    return (
        <section className="mt-5 space-y-4 text-sm">
            {verifiedEmpty ? (
                <>
                    <p className="metadata">
                        <strong>
                            Verze {versions.indexOf(version) + 1} · {version.name}
                        </strong>
                        {' · '}
                        {sources[version.source]} · Ověřeno {prague(verifiedAt)}
                    </p>
                    <p className="notice">
                        <strong>
                            Nové zprávy, odpovědi a přeposlání jsou bez osobního podpisu.
                        </strong>{' '}
                        {!active
                            ? 'Kampaň skončila. Doplněk už nic nevkládá.'
                            : baselineId
                              ? 'Je přiřazený pouze obrázek PF. Po skončení kampaně doplněk opět nic nevloží.'
                              : 'PF zatím není přiřazené. Po přiřazení doplněk vkládá pouze obrázek PF do konce kampaně.'}
                    </p>
                    {active && (
                        <div>
                            <h3 className="font-semibold">Náhled samotného PF</h3>
                            <p className="muted">Vložení do zprávy ověřte v Outlooku.</p>
                            <div className="preview">
                                <SignatureFrame html="" showPF />
                            </div>
                        </div>
                    )}
                </>
            ) : (
                <p className="notice">
                    <strong>Test připojení doplňku.</strong> Schránka zatím nemá ověřené nastavení
                    podpisu. Doplněk při psaní nevkládá podpis ani PF.
                </p>
            )}
            <div aria-live="polite">
                {activation === null ? (
                    <p className="warning">Údaje o spuštění jsou dočasně nedostupné.</p>
                ) : (
                    <>
                        <h3 className="font-semibold">
                            {activation.automatic > 0
                                ? 'Server zaznamenal automatické spuštění.'
                                : 'Server zatím nezaznamenal automatické spuštění.'}
                        </h3>
                        <p className="muted mt-1">Požadavky od posledního spuštění služby</p>
                        <dl className="mt-2 flex flex-wrap gap-x-10 gap-y-2">
                            <div>
                                <dt>Automaticky</dt>
                                <dd className="text-2xl font-semibold tabular-nums">
                                    {activation.automatic}
                                </dd>
                            </div>
                            <div>
                                <dt>Ručně</dt>
                                <dd className="text-2xl font-semibold tabular-nums">
                                    {activation.manual}
                                </dd>
                            </div>
                        </dl>
                    </>
                )}
            </div>
            <p>
                V Outlooku v této schránce otevřete novou zprávu bez příjemců. Zprávu neodesílejte.
                Po několika sekundách obnovte přehled.
            </p>
            <button type="button" className="secondary" disabled={busy} onClick={refresh}>
                <Icon name="refresh" />
                Obnovit přehled
            </button>
        </section>
    );
}

export function History({ account, open }: { account: Account; open: (id: string) => void }) {
    return (
        <ol className="divide-y divide-slate-200">
            {account.versions
                .map((version, index) => (
                    <li key={version.id}>
                        <button
                            type="button"
                            className="w-full space-y-1 py-4 text-left"
                            onClick={() => open(version.id)}
                        >
                            <strong>
                                Verze {index + 1} · {version.name}
                            </strong>
                            {version.id === account.baselineId && ' · Před kampaní'}
                            {version.id === account.verifiedId && ' · Zvolená'}
                            <span className="muted block">
                                {sources[version.source]} · {prague(version.createdAt)}
                            </span>
                            <span className="block text-sm">
                                {version.verifiedAt
                                    ? 'Ověřeno ' + prague(version.verifiedAt)
                                    : 'Neověřeno'}
                            </span>
                            <span className="muted block break-all font-mono">
                                {version.digest}
                            </span>
                        </button>
                    </li>
                ))
                .reverse()}
        </ol>
    );
}

interface PreviewProps {
    version: SignatureVersion;
    initialPF: boolean;
    allowPF: boolean;
    directoryOnly?: boolean;
}

// Only the server-generated projection enters the frame. Never render the archived source directly.
const frame =
    '<!doctype html><meta charset="utf-8"><meta name="referrer" content="no-referrer">' +
    "<meta http-equiv=\"Content-Security-Policy\" content=\"default-src 'none'; img-src https: data:; style-src 'unsafe-inline'; form-action 'none'; base-uri 'none'\">" +
    '<style>body{margin:0;font:15px/1.5 Calibri,sans-serif;color:#142646}img{max-width:100%;height:auto} [data-hagemann-pf]{margin-top:16px}</style><body inert>';

function SignatureFrame({ html, showPF }: { html: string; showPF: boolean }) {
    return (
        <iframe
            sandbox=""
            tabIndex={-1}
            referrerPolicy="no-referrer"
            title={html ? 'Náhled podpisu' : 'Náhled samotného PF'}
            srcDoc={frame + html + (showPF ? PF_HTML : '')}
            className={html ? (showPF ? 'with-pf' : '') : 'pf-only'}
        />
    );
}

export function Preview({ version, initialPF, allowPF, directoryOnly }: PreviewProps) {
    const [mode, setMode] = useState<Mode>(version.newPreview ? 'new' : 'reply');
    const [requestedPF, setShowPF] = useState(initialPF);
    const showPF = !directoryOnly && allowPF && requestedPF;
    const html = mode === 'new' ? version.newPreview : version.replyPreview;

    return (
        <>
            <div className="preview-tools flex flex-wrap items-center justify-between gap-3">
                <div className="flex gap-4 sm:gap-6">
                    <button
                        type="button"
                        aria-pressed={mode === 'new'}
                        onClick={() => setMode('new')}
                    >
                        <Icon name="mail" />
                        Nová zpráva
                    </button>
                    <button
                        type="button"
                        aria-pressed={mode === 'reply'}
                        onClick={() => setMode('reply')}
                    >
                        <Icon name="reply" />
                        Odpověď / přeposlání
                    </button>
                </div>
                {!directoryOnly && (
                    <button
                        type="button"
                        className="toggle"
                        role="switch"
                        disabled={!html || !allowPF}
                        aria-checked={showPF && !!html}
                        onClick={() => setShowPF(!showPF)}
                    >
                        Náhled s PF
                        <span />
                    </button>
                )}
            </div>
            <div className="preview">
                {html ? (
                    <SignatureFrame html={html} showPF={showPF} />
                ) : (
                    <p className="muted py-12 text-center">
                        Pro tento typ zprávy je podpis vypnutý.
                    </p>
                )}
            </div>
        </>
    );
}
