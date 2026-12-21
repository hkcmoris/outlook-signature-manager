import { useCallback, useEffect, useState } from 'react';
import { PILOT_EMAIL, type Dashboard } from '@outlook-signature-manager/shared';
import { AccountList, ActivationDetails, History, Preview } from './Accounts.js';
import { assignmentBlock, CampaignBanner, CampaignManager, managedInOutlook } from './Campaign.js';
import { ActivityDetails, ActivityOverview, type ActivityFilter } from './Directory.js';
import { GroupPf } from './GroupPf.js';
import { PendingReview, ReviewChecks } from './Review.js';
import { RoamingSignatures } from './RoamingSignatures.js';
import { SignatureForm } from './SignatureForm.js';
import {
    checkSession,
    logout,
    requestDashboard,
    requiresSession,
    type Session,
} from './adminAuth.js';
import { SignIn } from './SignIn.js';
import { Dialog, Icon, prague, sources, Status } from './ui.js';

const titles = {
    import: 'Importovat podpis',
    edit: 'Upravit podpis',
    history: 'Historie verzí',
    verify: 'Ověřit podpis',
    campaign: 'Kampaň PF 2027',
    resolve: 'Vyřešit konflikt',
};

type Modal = keyof typeof titles;

export function App() {
    return requiresSession(window.location.origin) ? <HostedAdmin /> : <Administration />;
}

function HostedAdmin() {
    const [session, setSession] = useState<Session>();
    useEffect(() => {
        let active = true;
        void checkSession(window.location.search).then((result) => {
            if (active) setSession(result);
        });
        function restore(event: PageTransitionEvent) {
            if (event.persisted) window.location.reload();
        }
        window.addEventListener('pageshow', restore);
        return () => {
            active = false;
            window.removeEventListener('pageshow', restore);
        };
    }, []);

    if (!session?.authenticated) return <SignIn session={session} />;
    return <Administration adminEmail={session.email} onSessionLost={setSession} />;
}

interface AdministrationProps {
    adminEmail?: string;
    onSessionLost?: (session: Session) => void;
}

function Administration({ adminEmail, onSessionLost }: AdministrationProps) {
    const [data, setData] = useState<Dashboard>();
    const [email, setEmail] = useState('');
    const [versionId, setVersionId] = useState('');
    const [modal, setModal] = useState<Modal>();
    const [busy, setBusy] = useState(false);
    const [error, setError] = useState('');
    const [notice, setNotice] = useState('');
    const [activityFilter, setActivityFilter] = useState<ActivityFilter>('all');
    const [refreshFailed, setRefreshFailed] = useState(false);

    const load = useCallback(async () => {
        setBusy(true);
        setError('');
        setNotice('');
        try {
            const result = await requestDashboard('dashboard', undefined, onSessionLost);
            setData(result);
            setRefreshFailed(false);
            setEmail((previous) => previous || result.accounts[0].email);
            setVersionId('');
        } catch {
            setError(
                adminEmail
                    ? 'Nepodařilo se načíst podpisy. Zkuste to znovu.'
                    : 'Nepodařilo se načíst podpisy. Zkontrolujte připojení k místní službě a obnovte přehled.',
            );
        } finally {
            setBusy(false);
        }
    }, [adminEmail, onSessionLost]);

    async function signOut() {
        setBusy(true);
        try {
            await logout();
            onSessionLost?.({ authenticated: false, reason: 'logout' });
            window.location.replace('/?auth=logout');
        } catch {
            setError('Odhlášení se nepodařilo potvrdit. Zkontrolujte připojení a zkuste to znovu.');
            setBusy(false);
        }
    }

    useEffect(() => {
        void load();
    }, [load]);
    useEffect(() => {
        if (!notice) return;
        const timer = setTimeout(() => setNotice(''), 4000);
        return () => clearTimeout(timer);
    }, [notice]);

    // Re-fetch once at the campaign boundary. Keep open forms pinned to their original revision.
    const campaign = data?.campaign;
    useEffect(() => {
        if (!campaign?.active || modal || busy) return;
        const delay = Date.parse(campaign.endsAt) - Date.now();
        const timer = setTimeout(
            () => void load(),
            Math.max(10000, Math.min(delay + 100, 2_147_483_647)),
        );
        return () => clearTimeout(timer);
    }, [campaign, modal, busy, load]);

    // Keep an open form on its original revision. Ignore any request still in
    // flight when a modal opens, a write starts or the user signs out.
    const monitor = !!adminEmail && !!data?.directory && !modal && !busy;
    useEffect(() => {
        if (!monitor) return;
        let current = true;
        let pending = false;
        async function refresh() {
            if (document.visibilityState !== 'visible' || pending) return;
            pending = true;
            try {
                const next = await requestDashboard('dashboard', undefined, (session) => {
                    if (current) onSessionLost?.(session);
                });
                if (!current) return;
                setData((previous) =>
                    previous && previous.revision > next.revision ? previous : next,
                );
                setRefreshFailed(false);
            } catch {
                if (current) setRefreshFailed(true);
            } finally {
                pending = false;
            }
        }
        const tick = () => void refresh();
        const timer = setInterval(tick, 60_000);
        document.addEventListener('visibilitychange', tick);
        return () => {
            current = false;
            clearInterval(timer);
            document.removeEventListener('visibilitychange', tick);
        };
    }, [monitor, onSessionLost]);

    function open(next?: Modal) {
        if (busy) return;
        setError('');
        setNotice('');
        setModal(next);
    }

    async function apply(path: string, payload: object, message: string) {
        if (!data || busy) return;
        setBusy(true);
        setError('');
        // Roaming defaults are pinned to an archived snapshot, independent of the add-in revision.
        const roaming = path === 'campaign/assign' && 'digest' in payload;
        try {
            setData(
                await requestDashboard(
                    path,
                    roaming ? payload : { ...payload, revision: data.revision },
                    onSessionLost,
                ),
            );
            setVersionId('');
            setModal(undefined);
            setNotice(message);
        } catch (reason) {
            const detail = reason instanceof Error ? reason.message : 'Změnu se nepodařilo uložit.';
            setError(roaming ? detail + ' Před dalším pokusem obnovte přehled.' : detail);
        } finally {
            setBusy(false);
        }
    }

    const accountMenu = adminEmail && (
        <div className="flex flex-wrap items-center gap-x-3 gap-y-1">
            <span className="muted break-all">{adminEmail}</span>
            <button
                type="button"
                className="text-btn"
                disabled={busy}
                onClick={() => void signOut()}
            >
                Odhlásit se
            </button>
        </div>
    );

    if (!data)
        return (
            <main className="mx-auto max-w-md space-y-4 p-8">
                <h1>Správa podpisů</h1>
                {accountMenu}
                {busy ? (
                    <p role="status">Načítám přehled…</p>
                ) : (
                    <>
                        <p role="alert">{error}</p>
                        <button className="primary" type="button" onClick={() => void load()}>
                            Zkusit znovu
                        </button>
                    </>
                )}
            </main>
        );

    const { accounts } = data;
    const account = accounts.find((item) => item.email === email) ?? accounts[0];
    const managed = managedInOutlook(account, data);
    const locked =
        managed ||
        account.directoryOnly ||
        account.activation !== undefined ||
        (data.mode === 'demo' && account.email === PILOT_EMAIL);
    const path = 'accounts/' + encodeURIComponent(account.email) + '/';
    const { versions, baselineId, conflict, verifiedId: current } = account;
    const latest = versions.at(-1);
    const selected = conflict ? baselineId : account.status === 'verified' ? current : latest?.id;
    const version = account.backupUnavailable
        ? undefined
        : versions.find((item) => item.id === (versionId || selected));
    const history = version?.id !== selected;
    const number = (id: string | null) => versions.findIndex((item) => item.id === id) + 1;
    const assigned = !managed && !account.directoryOnly && !!baselineId && data.campaign.active;
    const blocked = assignmentBlock(account, data);
    const saved = 'Verze byla uložena ke kontrole.';
    const allowPF =
        data.campaign.active &&
        (account.activation !== undefined || data.mode === 'demo' || data.campaign.exchangeCleared);
    const demoPreview = data.mode === 'demo' && data.revision === 0 && !!current;
    const errorBanner = error && <p role="alert">{error}</p>;

    return (
        <>
            <header className="masthead">
                <div
                    className={
                        adminEmail
                            ? 'wrap flex flex-wrap items-center justify-between gap-3 py-3'
                            : 'wrap flex items-center justify-between gap-3'
                    }
                >
                    <div className="flex flex-wrap items-center gap-x-5 gap-y-1">
                        <span className="wordmark">HAGEMANN</span>
                        <h1>Správa podpisů</h1>
                    </div>
                    <div className="flex flex-wrap items-center gap-3">
                        {accountMenu || (
                            <span className="hidden text-sm font-medium text-slate-500 sm:block">
                                Microsoft 365
                            </span>
                        )}
                        <span className="environment">
                            {data.mode === 'demo' ? 'Testovací režim' : 'Pilot'}
                        </span>
                        <button
                            className="icon-btn"
                            type="button"
                            disabled={busy}
                            onClick={() => void load()}
                            title="Obnovit přehled"
                            aria-label="Obnovit přehled"
                        >
                            <Icon name="refresh" />
                        </button>
                    </div>
                </div>
            </header>
            <main className="wrap space-y-5 py-5" aria-busy={busy} data-mode={data.mode}>
                <CampaignBanner data={data} manage={() => open('campaign')} />
                {data.groupPf && (
                    <GroupPf
                        group={data.groupPf}
                        accounts={accounts}
                        busy={busy}
                        onSessionLost={onSessionLost}
                        submit={async (command) => {
                            setBusy(true);
                            setError('');
                            try {
                                // Group commands carry a separate revision and pinned backup hashes.
                                setData(
                                    await requestDashboard(
                                        'campaign/assign',
                                        command,
                                        onSessionLost,
                                    ),
                                );
                                setRefreshFailed(false);
                            } finally {
                                setBusy(false);
                            }
                        }}
                    />
                )}
                {data.directory && (
                    <ActivityOverview
                        directory={data.directory}
                        accounts={accounts}
                        filter={activityFilter}
                        select={setActivityFilter}
                    />
                )}
                {refreshFailed && (
                    <p className="warning" role="status">
                        Automatické obnovení selhalo. Zobrazené údaje mohou být zastaralé. Další
                        pokus proběhne za minutu.
                    </p>
                )}
                {!managed &&
                    !account.directoryOnly &&
                    account.activation === undefined &&
                    data.mode === 'pilot' &&
                    data.campaign.active &&
                    !data.campaign.exchangeCleared && (
                        <p className="warning">
                            <strong>Nasazení PF čeká na kontrolu Exchange.</strong> Zatím můžete
                            podpis ověřit a zobrazit s PF v náhledu. Před nasazením zkontrolujte
                            pravidlo „HAGEMANN PF 2027 - temporary“.
                        </p>
                    )}
                {!modal && errorBanner}
                {notice && (
                    <p className="toast" role="status">
                        {notice}
                    </p>
                )}
                <div className={data.directory ? 'workspace with-directory' : 'workspace'}>
                    <AccountList
                        accounts={accounts}
                        activityFilter={data.directory ? activityFilter : undefined}
                        selected={account}
                        select={(next) => {
                            setEmail(next.email);
                            setVersionId('');
                        }}
                    />
                    <article className="panel detail">
                        <header className="flex flex-wrap items-center justify-between gap-3">
                            <div>
                                <div className="flex flex-wrap items-center gap-3">
                                    <h2>{account.name}</h2>
                                    {data.directory && (
                                        <span className="muted">
                                            {managed && !account.directoryOnly
                                                ? 'Archiv doplňku'
                                                : account.roaming
                                                  ? 'Verze pro doplněk'
                                                  : 'Záloha podpisu'}
                                        </span>
                                    )}
                                    <Status account={account} />
                                </div>
                                <p className="muted mt-1">
                                    {account.email} · {account.group}
                                </p>
                            </div>
                            {!locked && !conflict && (
                                <div className="flex flex-wrap gap-2">
                                    <button
                                        type="button"
                                        className={version ? 'secondary' : 'primary'}
                                        onClick={() => open('import')}
                                    >
                                        <Icon name="upload" />
                                        Importovat
                                    </button>
                                    {version && (
                                        <button
                                            className="primary"
                                            type="button"
                                            onClick={() => open('edit')}
                                        >
                                            <Icon name="pencil" />
                                            {history ? 'Vytvořit kopii' : 'Upravit'}
                                        </button>
                                    )}
                                </div>
                            )}
                        </header>

                        {!locked && conflict && (
                            <div className="warning flex flex-wrap items-center justify-between gap-3">
                                <p>
                                    Podpis se změnil během kampaně. Původní verze{' '}
                                    {number(baselineId)}, nová verze {number(current)}.
                                </p>
                                <button
                                    type="button"
                                    className="secondary"
                                    onClick={() => open('resolve')}
                                >
                                    Vyřešit konflikt
                                </button>
                            </div>
                        )}

                        {data.directory && <ActivityDetails account={account} managed={managed} />}
                        {managed && !account.directoryOnly && (
                            <p className="notice">
                                Roamingový podpis spravujete v části PF 2027 v Outlooku. Doplněk už
                                nevkládá starší verze podpisu.
                            </p>
                        )}
                        {data.mode === 'pilot' && (
                            <RoamingSignatures
                                account={account}
                                onSessionLost={onSessionLost}
                                controls={{
                                    busy,
                                    submit: (action, digest) =>
                                        void apply(
                                            'campaign/assign',
                                            { action, email: account.email, digest },
                                            'Požadavek na změnu výchozího podpisu byl přijat.',
                                        ),
                                }}
                            />
                        )}
                        {account.directoryOnly && !version ? null : account.activation !==
                          undefined ? (
                            <ActivationDetails
                                account={account}
                                active={data.campaign.active}
                                busy={busy}
                                refresh={() => void load()}
                            />
                        ) : version ? (
                            <>
                                <div className="metadata flex flex-wrap items-center justify-between gap-2">
                                    <span>
                                        <strong>
                                            Verze {number(version.id)} · {version.name}
                                        </strong>{' '}
                                        · {sources[version.source]} · {prague(version.createdAt)}
                                    </span>
                                    <button
                                        type="button"
                                        className="text-btn"
                                        onClick={() => open('history')}
                                    >
                                        <Icon name="history" />
                                        Historie ({versions.length})
                                    </button>
                                </div>
                                {history ? (
                                    <div className="notice flex flex-wrap items-center justify-between gap-2">
                                        <span>Prohlížíte jinou verzi z historie.</span>
                                        <button
                                            className="text-btn"
                                            onClick={() => setVersionId('')}
                                        >
                                            Zpět na vybranou verzi
                                        </button>
                                    </div>
                                ) : (
                                    !locked &&
                                    !version.verifiedAt &&
                                    !conflict && (
                                        <PendingReview
                                            displayed={number(version.id)}
                                            offered={number(baselineId ?? current)}
                                            demo={data.mode === 'demo'}
                                            edit={version.source === 'edit'}
                                            verify={() => open('verify')}
                                        />
                                    )
                                )}
                                <Preview
                                    key={[version.id, assigned, allowPF, demoPreview].join('-')}
                                    version={version}
                                    directoryOnly={managed || account.directoryOnly}
                                    allowPF={data.campaign.active}
                                    initialPF={
                                        allowPF &&
                                        ((assigned && baselineId === version.id) || demoPreview)
                                    }
                                />
                            </>
                        ) : (
                            <div className="empty">
                                <Icon name="mail" />
                                <strong>Podpis zatím chybí</strong>
                                <p>
                                    {locked
                                        ? 'Import bude dostupný v pilotním režimu.'
                                        : 'Importujte HTML nebo vložte podpis z Outlooku.'}
                                </p>
                            </div>
                        )}
                        <footer className="flex flex-wrap items-center justify-between gap-3">
                            <p>
                                <strong>
                                    {account.roaming?.pfCampaign ? 'PF 2027 v doplňku' : 'PF 2027'}
                                </strong>{' '}
                                ·{' '}
                                {assigned
                                    ? 'Přiřazeno k verzi ' +
                                      number(baselineId) +
                                      (allowPF ? '' : ' · Pozastaveno do kontroly Exchange')
                                    : blocked || 'Nepřiřazeno'}
                            </p>
                            {!account.directoryOnly && assigned && !conflict && !history && (
                                <button
                                    className="secondary"
                                    type="button"
                                    disabled={busy}
                                    onClick={() =>
                                        void apply(
                                            'campaign/restore',
                                            { email: account.email },
                                            account.activation !== undefined
                                                ? 'Přiřazení PF bylo zrušeno.'
                                                : 'Původní podpis byl obnoven.',
                                        )
                                    }
                                >
                                    {account.activation !== undefined
                                        ? 'Zrušit přiřazení PF'
                                        : 'Obnovit podpis bez PF'}
                                </button>
                            )}
                            {!blocked && !history && (
                                <button
                                    className="secondary"
                                    type="button"
                                    disabled={busy}
                                    onClick={() =>
                                        void apply(
                                            'campaign/assign',
                                            { email: account.email },
                                            'PF bylo přiřazeno.',
                                        )
                                    }
                                >
                                    <Icon name="star" />
                                    Přiřadit PF
                                </button>
                            )}
                        </footer>
                    </article>
                </div>
            </main>

            {modal && (!locked || modal === 'campaign' || modal === 'history') && (
                <Dialog title={titles[modal]} onClose={() => open()}>
                    {(modal === 'edit' || modal === 'import') && (
                        <SignatureForm
                            initial={modal === 'edit' ? version : undefined}
                            email={account.email}
                            onSave={(payload) => apply(path + 'versions', payload, saved)}
                        />
                    )}
                    {modal === 'history' && (
                        <History
                            account={account}
                            open={(id) => {
                                setVersionId(id);
                                open();
                            }}
                        />
                    )}
                    {modal === 'campaign' && (
                        <CampaignManager
                            data={data}
                            busy={busy}
                            apply={(command, group) =>
                                void apply(
                                    'campaign/' + command,
                                    { group },
                                    'Kampaň byla aktualizována.',
                                )
                            }
                        />
                    )}
                    {modal === 'verify' && latest && (
                        <form
                            className="space-y-5"
                            onSubmit={(event) => {
                                event.preventDefault();
                                void apply(
                                    path + 'versions/' + encodeURIComponent(latest.id) + '/verify',
                                    {},
                                    'Podpis byl ověřen.',
                                );
                            }}
                        >
                            <p>
                                {account.email} · Verze {versions.length} · {latest.name}
                            </p>
                            <ReviewChecks version={latest} />
                            {assigned && (
                                <p className="warning">
                                    Nová ověřená verze vyvolá konflikt s verzí před kampaní.
                                </p>
                            )}
                            <button className="primary" type="submit" disabled={busy}>
                                Potvrdit ověření
                            </button>
                        </form>
                    )}
                    {modal === 'resolve' && (
                        <div className="space-y-5">
                            <p>
                                U účtu {account.email} skončí přiřazení PF. Zvolte, kterou ověřenou
                                verzi ponechat. Obě zůstanou v historii.
                            </p>
                            <div className="flex flex-wrap gap-2">
                                <button
                                    type="button"
                                    className="primary"
                                    disabled={busy}
                                    onClick={() =>
                                        void apply(
                                            path + 'resolve',
                                            { keep: 'baseline' },
                                            'Původní podpis byl obnoven.',
                                        )
                                    }
                                >
                                    Obnovit původní verzi {number(baselineId)}
                                </button>
                                <button
                                    type="button"
                                    className="secondary"
                                    disabled={busy}
                                    onClick={() =>
                                        void apply(
                                            path + 'resolve',
                                            { keep: 'current' },
                                            'Nová verze byla zachována.',
                                        )
                                    }
                                >
                                    Ponechat novou verzi {number(current)}
                                </button>
                            </div>
                        </div>
                    )}
                    {errorBanner}
                </Dialog>
            )}
        </>
    );
}
