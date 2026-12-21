import { useState } from 'react';
import {
    PILOT_EMAIL,
    type Account,
    type GroupPfCommand,
    type GroupPfDashboard,
    type GroupPfOperation,
    type GroupPfRow,
    type GroupPfState,
} from '@outlook-signature-manager/shared';
import type { Session } from './adminAuth.js';
import { Dialog, Icon, prague } from './ui.js';
import { ReviewGroupPf } from './GroupPfPreview.js';
import { groupCommand, operations, rowId } from './groupPfActions.js';

const phases: Record<GroupPfState, string> = {
    waiting: 'Čeká na načtení',
    pilot: 'Samostatný pilot',
    review: 'Ke kontrole',
    approved: 'Schváleno',
    connecting: 'Připojování',
    preparing: 'Ukládání kopií',
    prepared: 'Kopie uloženy',
    exchange: 'Čeká na Exchange',
    activating: 'Přepínání',
    active: 'PF je výchozí',
    restoring: 'Probíhá obnova',
    restored: 'Obnoveno',
    conflict: 'Konflikt',
    error: 'Chyba',
    disconnected: 'Odpojeno',
};
const exceptions = {
    none: 'Bez ověření',
    waiting: 'Čeká',
    ready: 'Ověřeno',
    error: 'Chyba',
    reverting: 'Vrací se',
};
const batch: GroupPfOperation[] = ['approve', 'verify', 'prepare', 'start', 'stop', 'disconnect'];
const needsHelp = (row: GroupPfRow, stale: boolean) =>
    row.state === 'error' ||
    row.state === 'conflict' ||
    row.exchange === 'error' ||
    (!stale && !row.member && row.state !== 'disconnected');

interface Props {
    group: GroupPfDashboard;
    accounts: Account[];
    busy: boolean;
    onSessionLost?: (session: Session) => void;
    submit: (command: GroupPfCommand) => Promise<void>;
}

function groupStatus(row: GroupPfRow, stale: boolean) {
    if (needsHelp(row, stale)) return 'conflict';
    if (row.state === 'active' || row.state === 'restored') return 'verified';
    if (row.state === 'waiting' || row.state === 'pilot' || row.state === 'disconnected')
        return 'missing';
    return 'pending';
}

export function GroupPf({ group, accounts, busy, onSessionLost, submit }: Props) {
    const [expanded, setExpanded] = useState(false);
    const [search, setSearch] = useState('');
    const [filter, setFilter] = useState('all');
    const [picked, setPicked] = useState(new Set<string>());
    const [reviewed, setReviewed] = useState(new Set<string>());
    const [preview, setPreview] = useState<string>();
    const [pending, setPending] = useState<GroupPfCommand>();
    const [message, setMessage] = useState('');
    const [error, setError] = useState('');
    const { rows, ended, enabled, endsAt, stale } = group;
    const shown = rows.filter(
        (row) =>
            (filter === 'all' ||
                (filter === 'attention'
                    ? needsHelp(row, stale)
                    : filter === 'review'
                      ? !!row.digest && !row.verified && row.state !== 'pilot'
                      : row.state === filter)) &&
            (row.name + ' ' + row.email)
                .toLocaleLowerCase('cs')
                .includes(search.trim().toLocaleLowerCase('cs')),
    );
    const selected = rows.filter((row) => picked.has(rowId(row)));
    const currentPreview = rows.find((row) => preview === rowId(row) && row.member);
    const pilot = selected.some((row) => row.email === PILOT_EMAIL);
    const active = rows.filter((row) => row.state === 'active').length;
    const attention = rows.filter((row) => needsHelp(row, stale)).length;
    const reviewedCount = selected.filter((row) => reviewed.has(rowId(row))).length;
    const status = ended ? 'Ukončeno' : enabled ? 'Skupina schválena' : 'Jednotlivé schránky';
    const selectionChanged = selected.length !== picked.size;
    const pendingChanged =
        pending &&
        (pending.revision !== group.revision ||
            (pending.targets.length > 0 && selectionChanged) ||
            !groupCommand(group, pending.operation, selected, reviewed));
    const mixedPilot = (row: GroupPfRow) =>
        selected.length > 0 && (row.email === PILOT_EMAIL) !== pilot;

    function choose(row: GroupPfRow, checked: boolean) {
        const next = new Set(picked);
        if (checked) next.add(rowId(row));
        else next.delete(rowId(row));
        setPicked(next);
    }
    function action(operation: GroupPfOperation, className: string) {
        const command = groupCommand(group, operation, selected, reviewed);
        return (
            <button
                key={operation}
                type="button"
                className={className}
                disabled={busy || !command || (selectionChanged && command.targets.length > 0)}
                onClick={() => {
                    if (command) {
                        setError('');
                        setMessage('');
                        setPending(command);
                    }
                }}
            >
                {operations[operation].label}
            </button>
        );
    }
    async function confirm(command: GroupPfCommand) {
        try {
            await submit(command);
            setPending(undefined);
            setMessage('Požadavek přijat. Výsledek sledujte ve sloupci Stav PF.');
            if (command.operation !== 'approve' && command.operation !== 'verify')
                setPicked(new Set());
        } catch (reason) {
            setError(
                (reason instanceof Error ? reason.message : 'Požadavek se nezdařil.') +
                    ' Před dalším pokusem obnovte přehled.',
            );
        }
    }

    return (
        <section className="panel activity-overview space-y-3" aria-labelledby="group-pf-heading">
            <header className="flex flex-wrap items-center justify-between gap-3">
                <div className="space-y-1">
                    <div className="flex flex-wrap items-center gap-2">
                        <h2 id="group-pf-heading">PF 2027 v Outlooku</h2>
                        <span
                            className={`status ${ended ? 'missing' : enabled ? 'verified' : 'pending'}`}
                        >
                            {status}
                        </span>
                    </div>
                    <p className="muted">
                        Podpisy HAGEMANN · Ověřené zálohy{' '}
                        {rows.filter((row) => row.verified).length} · S výchozím PF {active}
                        {attention > 0 && (
                            <strong className="cloud-error"> · Vyžaduje zásah {attention}</strong>
                        )}
                    </p>
                </div>
                <button
                    type="button"
                    className="secondary"
                    aria-expanded={expanded}
                    aria-controls="group-pf-controls"
                    onClick={() => setExpanded(!expanded)}
                >
                    <Icon name="people" />
                    {expanded ? 'Sbalit přehled' : 'Spravovat roamingové podpisy'}
                </button>
            </header>
            {expanded && (
                <div
                    id="group-pf-controls"
                    className="space-y-3 border-t border-slate-200 pt-3 text-sm"
                >
                    <div className="flex flex-wrap items-center justify-between gap-3">
                        <p>Konec {prague(endsAt)} (Praha) · Interní i externí příjemci</p>
                        {!ended && (
                            <div className="flex flex-wrap gap-2">
                                {!enabled && action('start-group', 'primary')}
                                {(enabled || rows.some((row) => row.selected)) &&
                                    action('stop-group', 'secondary')}
                            </div>
                        )}
                    </div>
                    {enabled && !ended && (
                        <p className="notice">
                            Po povolení přístupu a ověření záloh se do kampaně automaticky zařadí i
                            noví členové. Ondřejův převod se spouští samostatně.
                        </p>
                    )}
                    {stale && (
                        <p className="warning">
                            Členství nelze ověřit. Nová přiřazení jsou pozastavená.
                        </p>
                    )}
                    <div className="flex flex-wrap items-end gap-3">
                        <label className="search grow">
                            <Icon name="search" />
                            <input
                                type="search"
                                aria-label="Najít schránku pro PF"
                                placeholder="Jméno nebo e-mail"
                                value={search}
                                onChange={(e) => setSearch(e.target.value)}
                            />
                        </label>
                        <label>
                            <select
                                aria-label="Filtrovat schránky pro PF"
                                value={filter}
                                onChange={(e) => setFilter(e.target.value)}
                            >
                                <option value="all">Všechny schránky ({rows.length})</option>
                                <option value="review">Zálohy ke kontrole</option>
                                <option value="waiting">Čeká na načtení</option>
                                <option value="prepared">Připravené kopie</option>
                                <option value="active">Aktivní PF</option>
                                <option value="attention">Vyžaduje zásah</option>
                            </select>
                        </label>
                        <button
                            type="button"
                            className="text-btn"
                            onClick={() => setPicked(new Set())}
                            disabled={!picked.size}
                        >
                            Zrušit výběr
                        </button>
                    </div>
                    <div className="max-h-[50dvh] overflow-auto rounded-lg border border-slate-200">
                        <table className="group-pf-table w-full min-w-220 text-left text-sm">
                            <caption className="sr-only">
                                Schránky skupinové kampaně PF 2027
                            </caption>
                            <thead className="sticky top-0 bg-slate-100">
                                <tr>
                                    <th>Schránka</th>
                                    <th>Přístup</th>
                                    <th>Záloha a náhled</th>
                                    <th>Výjimka Exchange</th>
                                    <th>Stav PF</th>
                                </tr>
                            </thead>
                            <tbody className="divide-y divide-slate-200">
                                {shown.map((row) => {
                                    const id = rowId(row);
                                    const checked = picked.has(id);
                                    const synced = accounts.find(
                                        (account) => account.email === row.email,
                                    )?.roaming?.syncedAt;
                                    const special = row.state === 'pilot';
                                    return (
                                        <tr
                                            key={id}
                                            className={checked ? 'bg-blue-50' : 'hover:bg-slate-50'}
                                        >
                                            <td>
                                                <label className="check-label">
                                                    <input
                                                        type="checkbox"
                                                        disabled={
                                                            special ||
                                                            busy ||
                                                            row.state === 'disconnected' ||
                                                            mixedPilot(row) ||
                                                            (!row.digest &&
                                                                !row.approved &&
                                                                !row.selected)
                                                        }
                                                        checked={checked}
                                                        onChange={(event) =>
                                                            choose(row, event.target.checked)
                                                        }
                                                    />
                                                    <span className="break-all">
                                                        {row.name}{' '}
                                                        <span className="muted">
                                                            · {row.variant.toUpperCase()}
                                                        </span>
                                                        <span className="muted block">
                                                            {row.email}
                                                        </span>
                                                    </span>
                                                </label>
                                                {!stale && !row.member && (
                                                    <span className="cloud-error">
                                                        Mimo skupinu
                                                    </span>
                                                )}
                                            </td>
                                            <td>
                                                {special
                                                    ? 'Samostatný'
                                                    : row.connected
                                                      ? 'Připojeno'
                                                      : row.approved
                                                        ? 'Povoleno'
                                                        : 'Nepovoleno'}
                                            </td>
                                            <td>
                                                {special
                                                    ? 'Mimo správu'
                                                    : row.verified
                                                      ? 'Ověřeno'
                                                      : reviewed.has(id)
                                                        ? 'Zkontrolováno'
                                                        : row.digest
                                                          ? 'Neověřeno'
                                                          : 'Čeká na načtení'}
                                                {synced && (
                                                    <span className="muted block">
                                                        Načteno {prague(synced)}
                                                    </span>
                                                )}
                                                {!special && row.digest && row.member && (
                                                    <button
                                                        type="button"
                                                        className="text-btn"
                                                        disabled={mixedPilot(row)}
                                                        aria-label={'Náhledy pro ' + row.email}
                                                        onClick={() => setPreview(id)}
                                                    >
                                                        Porovnat podpisy
                                                    </button>
                                                )}
                                            </td>
                                            <td>{special ? '—' : exceptions[row.exchange]}</td>
                                            <td className="max-w-72">
                                                <span
                                                    className={'status ' + groupStatus(row, stale)}
                                                >
                                                    {phases[row.state]}
                                                </span>
                                                {row.manualStop && (
                                                    <p className="muted">Ručně vypnuto</p>
                                                )}
                                                {row.reason && (
                                                    <p className="muted mt-1 wrap-anywhere">
                                                        {row.reason}
                                                    </p>
                                                )}
                                            </td>
                                        </tr>
                                    );
                                })}
                            </tbody>
                        </table>
                        {!shown.length && (
                            <p className="muted p-5 text-center">
                                Tomuto filtru neodpovídá žádná schránka.
                            </p>
                        )}
                    </div>
                    {selectionChanged && (
                        <p className="warning">
                            Některá vybraná schránka nebo záloha se mezitím změnila. Zrušte výběr a
                            zkontrolujte náhledy znovu.
                        </p>
                    )}
                    {!selected.length ? (
                        <p className="muted">
                            Porovnejte podpisy a označte zkontrolované zálohy. Změny pro jednu i
                            více schránek potvrdíte ve výběru.
                        </p>
                    ) : (
                        <div className="space-y-2">
                            <strong>
                                Vybráno {selected.length} · Zkontrolováno {reviewedCount}
                            </strong>
                            {selected.some((row) => !shown.includes(row)) && (
                                <p className="warning">Výběr zahrnuje i schránky skryté filtrem.</p>
                            )}
                            {pilot && (
                                <p className="notice">
                                    Ondřejův převod probíhá samostatně. Po vytvoření kopie OM s PF
                                    znovu porovnejte oba náhledy před přepnutím.
                                </p>
                            )}
                            <div className="flex flex-wrap items-center gap-2">
                                {batch.map((op) =>
                                    action(op, op === 'start' ? 'primary' : 'secondary'),
                                )}
                            </div>
                        </div>
                    )}
                    {message && (
                        <p className="notice" role="status">
                            {message}
                        </p>
                    )}
                </div>
            )}
            {preview &&
                (currentPreview ? (
                    <ReviewGroupPf
                        key={preview}
                        row={currentPreview}
                        onSessionLost={onSessionLost}
                        onClose={() => setPreview(undefined)}
                        onReviewed={() => {
                            setReviewed(new Set(reviewed).add(preview));
                            choose(currentPreview, true);
                            setPreview(undefined);
                        }}
                    />
                ) : (
                    <Dialog title="Záloha se změnila" onClose={() => setPreview(undefined)}>
                        <p>Otevřete aktuální náhledy znovu.</p>
                    </Dialog>
                ))}
            {pending && (
                <Dialog
                    title={operations[pending.operation].label}
                    onClose={() => {
                        if (!busy) setPending(undefined);
                    }}
                >
                    <div className="space-y-4">
                        <p>{operations[pending.operation].description}</p>
                        {!pending.targets.length ? (
                            <strong>Celá skupina Podpisy HAGEMANN</strong>
                        ) : (
                            <ul className="max-h-48 divide-y divide-slate-200 overflow-auto text-sm break-all">
                                {pending.targets.map(({ email }) => (
                                    <li key={email} className="py-1">
                                        {email}
                                    </li>
                                ))}
                            </ul>
                        )}
                        {pilot && pending.operation === 'start' && (
                            <p className="warning">
                                U Ondřeje se zastaví automatické vkládání verze 3 doplňkem. Obě
                                volby přejdou na OM s PF a po kampani zpět na původní OM.
                            </p>
                        )}
                        {enabled &&
                            !ended &&
                            (pending.operation === 'approve' || pending.operation === 'verify') && (
                                <p className="warning">
                                    Po splnění všech podmínek se připravené schránky automaticky
                                    přepnou na PF. Ondřejův účet vyžaduje samostatné spuštění.
                                </p>
                            )}
                        {(pending.operation === 'start' || pending.operation === 'start-group') && (
                            <p className="warning">
                                Při přechodu a u klientů bez roamingového podpisu může PF chybět.
                                Obnova začíná {prague(endsAt)} (Praha).
                            </p>
                        )}
                        {error && <p role="alert">{error}</p>}
                        {pendingChanged && (
                            <p className="warning">Stav se změnil. Zkontrolujte výběr znovu.</p>
                        )}
                        <div className="flex flex-wrap gap-2">
                            <button
                                className={
                                    pending.operation.startsWith('stop') ||
                                    pending.operation === 'disconnect'
                                        ? 'danger'
                                        : 'primary'
                                }
                                type="button"
                                disabled={busy || !!error || pendingChanged}
                                onClick={() => void confirm(pending)}
                            >
                                Potvrdit
                            </button>
                            <button
                                className="secondary"
                                type="button"
                                disabled={busy}
                                onClick={() => setPending(undefined)}
                            >
                                Zrušit
                            </button>
                        </div>
                    </div>
                </Dialog>
            )}
        </section>
    );
}
