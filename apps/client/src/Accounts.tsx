import { useState } from 'react';
import {
    PF_HTML,
    type Account,
    type Mode,
    type SignatureVersion,
} from '@outlook-signature-manager/shared';
import { Icon, prague, sources, Status, statuses } from './ui.js';

interface AccountListProps {
    accounts: Account[];
    selected: Account;
    select: (account: Account) => void;
}

export function AccountList({ accounts, selected, select }: AccountListProps) {
    const [query, setQuery] = useState('');
    const [filter, setFilter] = useState('');
    const filtered = accounts.filter((account) => {
        const text = [account.name, account.email, account.group].join(' ').toLowerCase();
        const matches =
            filter === 'conflict' ? account.conflict : !filter || account.status === filter;
        return matches && text.includes(query.trim().toLowerCase());
    });

    return (
        <aside className="panel directory">
            <div className="space-y-4 p-5">
                <div className="flex items-center justify-between gap-2">
                    <h2>
                        Zaměstnanci <span className="muted">{accounts.length}</span>
                    </h2>
                    <select
                        className="status-filter"
                        aria-label="Stav podpisu"
                        value={filter}
                        onChange={(event) => setFilter(event.target.value)}
                    >
                        <option value="">Všechny stavy</option>
                        {Object.entries(statuses).map(([key, text]) => (
                            <option key={key} value={key}>
                                {text} ({accounts.filter((a) => a.status === key).length})
                            </option>
                        ))}
                        {accounts.some((a) => a.conflict) && (
                            <option value="conflict">Konflikt</option>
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
            <div className="roster">
                {filtered.map((account) => (
                    <button
                        type="button"
                        className="employee"
                        key={account.email}
                        onClick={() => select(account)}
                        aria-pressed={account.email === selected.email}
                    >
                        <span className="avatar" aria-hidden="true">
                            {account.name
                                .split(' ')
                                .map((word) => word[0])
                                .slice(0, 2)}
                        </span>
                        <span className="min-w-0">
                            <strong>{account.name}</strong>
                            <span className="muted block truncate">{account.email}</span>
                        </span>
                        <Status account={account} />
                    </button>
                ))}
                {!filtered.length && <p className="muted px-5 py-8">Nenalezen žádný účet.</p>}
            </div>
        </aside>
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
}

// Only the server-generated projection enters the frame. Never render the archived source directly.
const frame =
    '<!doctype html><meta charset="utf-8"><meta name="referrer" content="no-referrer">' +
    "<meta http-equiv=\"Content-Security-Policy\" content=\"default-src 'none'; img-src https: data:; style-src 'unsafe-inline'; form-action 'none'; base-uri 'none'\">" +
    '<style>body{margin:0;font:15px/1.5 Calibri,sans-serif;color:#142646}img{max-width:100%;height:auto} [data-hagemann-pf]{margin-top:16px}</style><body inert>';

export function Preview({ version, initialPF, allowPF }: PreviewProps) {
    const [mode, setMode] = useState<Mode>(version.newPreview ? 'new' : 'reply');
    const [requestedPF, setShowPF] = useState(initialPF);
    const showPF = allowPF && requestedPF;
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
            </div>
            <div className="preview">
                {html ? (
                    <iframe
                        sandbox=""
                        tabIndex={-1}
                        referrerPolicy="no-referrer"
                        title="Náhled podpisu"
                        srcDoc={frame + html + (showPF ? PF_HTML : '')}
                        className={showPF ? 'with-pf' : ''}
                    />
                ) : (
                    <p className="muted py-12 text-center">
                        Pro tento typ zprávy je podpis vypnutý.
                    </p>
                )}
            </div>
        </>
    );
}
