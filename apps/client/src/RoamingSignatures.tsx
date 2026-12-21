import { useEffect, useState } from 'react';
import {
    LUCIE_EMAIL,
    PF_HTML,
    PF_SK_URL,
    PF_URL,
    type Account,
    type RoamingSignature,
    type RoamingSnapshot,
    type RoamingStatus,
} from '@outlook-signature-manager/shared';
import { requestCloudSnapshot, requestDashboard, type Session } from './adminAuth.js';
import { canStart, RoamingCampaign, type CampaignControls } from './RoamingCampaign.js';
import { prague } from './ui.js';

export const cloudStates = {
    waiting: { label: 'Čeká na první načtení', short: 'Čeká', style: 'missing' },
    ok: { label: 'Načteno', short: 'Načteno', style: 'verified' },
    consent: { label: 'Chybí souhlas', short: 'Chybí souhlas', style: 'pending' },
    error: { label: 'Načtení se nezdařilo', short: 'Chyba', style: 'unavailable' },
};

export function CloudStatus({ roaming }: { roaming: RoamingStatus }) {
    const { state } = roaming;
    return (
        <span className={`cloud-state cloud-${state}`}>Outlook · {cloudStates[state].short}</span>
    );
}

export function CloudOverview({ accounts }: { accounts: Account[] }) {
    let total = 0;
    const counts = { ok: 0, waiting: 0, error: 0, consent: 0 };
    for (const { roaming } of accounts) {
        if (!roaming) continue;
        total++;
        counts[roaming.state]++;
    }
    if (!total) return null;
    return (
        <div className="mt-3 flex flex-wrap items-baseline gap-x-4 gap-y-1 border-t border-slate-200 pt-3 text-sm tabular-nums">
            <h3 className="font-semibold">Cloudové podpisy v Outlooku</h3>
            <span className="cloud-ok">
                Načteno {counts.ok} z {total}
            </span>
            <span className="muted">Čeká {counts.waiting}</span>
            {counts.consent > 0 && (
                <span className="cloud-consent">Chybí souhlas {counts.consent}</span>
            )}
            {counts.error > 0 && <span className="cloud-error">Chyba {counts.error}</span>}
        </div>
    );
}

// Only an expanded PF preview may load the fixed campaign asset.
const frame =
    '<!doctype html><meta charset="utf-8"><meta name="referrer" content="no-referrer">' +
    "<meta http-equiv=\"Content-Security-Policy\" content=\"default-src 'none'; img-src data:; style-src 'unsafe-inline'; form-action 'none'; base-uri 'none'\">" +
    '<style>body{font:15px/1.5 Calibri,sans-serif;color:#142646}img{max-width:100%;height:auto}</style><body inert>';
const pfFrame = frame.replace('img-src data:', 'img-src data: ' + PF_URL);

function pfSource(preview: string) {
    return [PF_URL, PF_SK_URL].find((url) => preview.includes(`<img src="${url}"`));
}

export function roamingDocument(preview: string): string {
    const image = pfSource(preview);
    return (image ? frame.replace('img-src data:', 'img-src data: ' + image) : frame) + preview;
}

function SignatureDetails({ signature }: { signature: RoamingSignature }) {
    const { name, formats, preview, text } = signature;
    const [open, setOpen] = useState(false);
    const hasPf = !!pfSource(preview);
    return (
        <details name="roaming-signatures" onToggle={(event) => setOpen(event.currentTarget.open)}>
            <summary className="cursor-pointer py-2 font-semibold text-blue-800">
                Náhled podpisu {name}
                <span className="muted ml-2">{formats.join(' · ').toUpperCase()}</span>
            </summary>
            {preview && (!hasPf || open) && (
                <iframe
                    title={`Cloudový podpis ${name}`}
                    sandbox=""
                    referrerPolicy="no-referrer"
                    loading="lazy"
                    srcDoc={roamingDocument(preview)}
                    className={`w-full rounded-lg border border-slate-200 ${hasPf ? 'h-160' : 'h-72'}`}
                />
            )}
            {text && (
                <details className="mt-2">
                    <summary className="cursor-pointer font-semibold">Prostý text</summary>
                    <pre className="my-2 whitespace-pre-wrap">{text}</pre>
                </details>
            )}
        </details>
    );
}

interface SessionProps {
    onSessionLost?: (session: Session) => void;
}

type Trial = NonNullable<RoamingStatus['pfTrial']>;
const trialMessages = {
    ready: 'Test je připraven.',
    queued: 'Čeká na automatické spuštění doplňku. Otevřete v Luciině Outlooku novou zprávu bez příjemců.',
    running: 'Probíhá kontrola a zápis podpisu do Outlooku.',
    active: 'Podpis s PF je výchozí. Zkontrolujte novou zprávu bez příjemců.',
    restored: 'Obě výchozí volby jsou zpět na „MTZ podpis“. Kopie s PF zůstala v Outlooku.',
    conflict: 'Podpis nebo výchozí volby se mezitím změnily. Zkontrolujte obě volby v Outlooku.',
    error: 'Test se nezdařil. Zkontrolujte podpis i obě výchozí volby v Outlooku.',
};

function TrialStatus({ trial }: { trial: Trial }) {
    const warning = trial.state === 'error' || trial.state === 'conflict';
    return (
        <p role="status" className={warning ? 'warning' : 'notice'}>
            <strong>MTZ podpis PF 2027</strong> · {trialMessages[trial.state]}
            {trial.state === 'active' && trial.restoreAt && (
                <> Plánovaný návrat {prague(trial.restoreAt)} (Praha).</>
            )}
            {warning && trial.reason && <> ({trial.reason})</>}
        </p>
    );
}

function TrialPreview({ snapshot, onSessionLost }: SessionProps & { snapshot: RoamingSnapshot }) {
    const [open, setOpen] = useState(false);
    const [result, setResult] = useState<Trial | 'posting' | 'unknown'>();
    const source = snapshot.signatures.find(({ name }) => name === 'MTZ podpis');
    const saved = snapshot.signatures.some(({ name }) => name === 'MTZ podpis PF 2027');
    if (
        !source?.preview ||
        snapshot.newMessage !== source.name ||
        snapshot.replyAndForward !== source.name ||
        !/^[a-f0-9]{64}$/.test(snapshot.digest) ||
        (saved && snapshot.signatures.length !== 4)
    )
        return <p className="warning">Uložená kopie nesplňuje podmínky testu PF.</p>;

    async function queue() {
        if (result) return;
        setResult('posting');
        try {
            const dashboard = await requestDashboard(
                'campaign/assign',
                { action: 'test-roaming-pf', email: LUCIE_EMAIL, digest: snapshot.digest },
                onSessionLost,
            );
            const trial = dashboard.accounts.find(({ email }) => email === LUCIE_EMAIL)?.roaming
                ?.pfTrial;
            setResult(trial && trial.state !== 'ready' ? trial : 'unknown');
        } catch {
            // An interrupted response may follow a successful submission. Never auto-retry.
            setResult('unknown');
        }
    }

    if (result === 'unknown')
        return (
            <p className="warning" role="alert">
                Zařazení testu se nepodařilo potvrdit. Obnovte přehled a zkontrolujte stav v
                Outlooku.
            </p>
        );
    if (result && result !== 'posting') return <TrialStatus trial={result} />;
    return (
        <details className="notice" onToggle={(event) => setOpen(event.currentTarget.open)}>
            <summary className="cursor-pointer font-semibold">
                Vyzkoušet MTZ podpis PF 2027 v Outlooku
            </summary>
            {open && (
                <div className="mt-3 space-y-3">
                    <iframe
                        title="Náhled MTZ podpis PF 2027"
                        sandbox=""
                        referrerPolicy="no-referrer"
                        srcDoc={pfFrame + source.preview + PF_HTML}
                        className="h-128 w-full rounded-lg border border-slate-200 bg-white"
                    />
                    <p>
                        {saved
                            ? 'Při automatickém spuštění doplňku se znovu ověří uložená kopie s PF.'
                            : 'Při automatickém spuštění doplňku se do Outlooku uloží samostatná kopie s PF.'}{' '}
                        Na 3 minuty bude výchozí pro nové zprávy, odpovědi a přeposlání. Poté se obě
                        volby automaticky vrátí na „MTZ podpis“. Kopie zůstane uložená.
                    </p>
                    <p>
                        Pravidlo Exchange zůstane beze změny. Během testu nic neodesílejte, PF by se
                        mohlo zdvojit.
                    </p>
                    <button
                        className="primary"
                        type="button"
                        disabled={!!result}
                        onClick={() => void queue()}
                    >
                        {result ? 'Zařazuji test…' : 'Spustit test na 3 minuty'}
                    </button>
                </div>
            )}
        </details>
    );
}

interface SnapshotProps extends SessionProps {
    testReady?: boolean;
    campaign?: RoamingStatus['pfCampaign'];
    controls?: CampaignControls;
}

function Snapshot({
    snapshot,
    testReady,
    campaign,
    controls,
    onSessionLost,
}: SnapshotProps & { snapshot: RoamingSnapshot }) {
    return (
        <>
            <dl className="flex flex-wrap gap-x-10 gap-y-2">
                <div>
                    <dt className="muted">Výchozí pro nové zprávy</dt>
                    <dd className="font-semibold">{snapshot.newMessage || 'Bez podpisu'}</dd>
                </div>
                <div>
                    <dt className="muted">Výchozí pro odpovědi a přeposlání</dt>
                    <dd className="font-semibold">{snapshot.replyAndForward || 'Bez podpisu'}</dd>
                </div>
            </dl>
            {snapshot.signatures.length ? (
                <div className="divide-y divide-slate-200">
                    {snapshot.signatures.map((signature) => (
                        <SignatureDetails key={signature.name} signature={signature} />
                    ))}
                </div>
            ) : (
                <p>V Outlooku nejsou uložené žádné cloudové podpisy.</p>
            )}
            <p className="muted">
                Kopie z {prague(snapshot.createdAt)}
                {snapshot.signatures.length > 0 &&
                    ' · Odkazy jsou vypnuté. Z externích obrázků se načítá pouze firemní PF.'}
            </p>
            {campaign && (
                <RoamingCampaign
                    key={[
                        snapshot.digest,
                        campaign.state,
                        campaign.exchangeAfter,
                        campaign.offline,
                    ].join('-')}
                    snapshot={snapshot}
                    campaign={campaign}
                    controls={controls}
                />
            )}
            {testReady && (
                <TrialPreview
                    key={snapshot.digest}
                    snapshot={snapshot}
                    onSessionLost={onSessionLost}
                />
            )}
        </>
    );
}

// The parent keys this component by mailbox and version. Changing either discards
// the old preview immediately, even while the next request is pending.
function SelectedSnapshot({ digest, onSessionLost, ...props }: SnapshotProps & { digest: string }) {
    const [result, setResult] = useState<RoamingSnapshot | 'error'>();
    const [attempt, setAttempt] = useState(0);
    useEffect(() => {
        const controller = new AbortController();
        const { signal } = controller;
        void requestCloudSnapshot(digest, signal, onSessionLost)
            .then((snapshot) => {
                if (!signal.aborted) setResult(snapshot);
            })
            .catch(() => {
                if (!signal.aborted) setResult('error');
            });
        return () => controller.abort();
    }, [digest, onSessionLost, attempt]);
    if (!result) return <p role="status">Načítám uloženou kopii…</p>;
    if (result === 'error') {
        return (
            <div className="warning flex flex-wrap items-center justify-between gap-2" role="alert">
                <p>Kopii se nepodařilo načíst. Pokud se podpis změnil, obnovte přehled.</p>
                <button
                    type="button"
                    className="secondary"
                    onClick={() => {
                        setResult(undefined);
                        setAttempt((previous) => previous + 1);
                    }}
                >
                    Zkusit znovu
                </button>
            </div>
        );
    }
    return <Snapshot snapshot={result} onSessionLost={onSessionLost} {...props} />;
}

export function RoamingSignatures({
    account,
    onSessionLost,
    controls,
}: SessionProps & { account: Pick<Account, 'email' | 'roaming'>; controls?: CampaignControls }) {
    if (!account.roaming) return null;
    const { state, attemptedAt, syncedAt, snapshot, detailDigest, automatic } = account.roaming;
    const lucie = account.email === LUCIE_EMAIL;
    const campaign = lucie ? account.roaming.pfCampaign : undefined;
    const trial = lucie && !campaign ? account.roaming.pfTrial : undefined;
    const fresh = state === 'ok' && automatic !== false;
    const props: SnapshotProps = {
        testReady: trial?.state === 'ready' && fresh,
        campaign:
            campaign && canStart(campaign) && fresh && (snapshot || detailDigest)
                ? campaign
                : undefined,
        controls,
        onSessionLost,
    };
    const { label, style } = cloudStates[state];
    return (
        <section
            key={account.email}
            aria-labelledby="roaming-heading"
            className="mt-4 space-y-3 border-y border-slate-200 py-4 text-sm wrap-anywhere"
        >
            <div className="flex flex-wrap items-center gap-2">
                <h3 id="roaming-heading" className="font-semibold">
                    Cloudové podpisy v Outlooku
                </h3>
                <span role="status" className={`status ${style}`}>
                    {label}
                </span>
                {!trial && !campaign && <span className="muted">Pouze ke čtení</span>}
            </div>
            {automatic === false ? (
                <p>
                    Jednorázový test načtení při psaní zprávy z této adresy. Doplněk nežádá o
                    souhlas a pokus automaticky neopakuje.
                </p>
            ) : (
                <p>
                    Doplněk načítá podpisy automaticky při psaní nové zprávy, odpovědi nebo
                    přeposlání z této schránky. Po úspěchu používá 15 minut uloženou kopii. Po chybě
                    se může pokusit znovu za minutu při dalším psaní.
                </p>
            )}
            {!campaign && (
                <p className="muted">
                    Načtení nemění podpisy v Outlooku, podpis vkládaný doplňkem ani kampaň PF.
                </p>
            )}
            {state === 'consent' && (
                <p className="warning">
                    Chybí souhlas se čtením nastavení schránky (MailboxSettings.Read).
                </p>
            )}
            {(attemptedAt || syncedAt) && (
                <p className="muted flex flex-wrap gap-x-4 gap-y-1">
                    {attemptedAt && <span>Poslední pokus {prague(attemptedAt)}</span>}
                    {syncedAt && <span>Poslední úspěšné načtení {prague(syncedAt)}</span>}
                </p>
            )}
            {state !== 'ok' && (detailDigest || snapshot) && (
                <p className="warning">Poslední uložená kopie může být zastaralá.</p>
            )}
            {trial && trial.state !== 'ready' && <TrialStatus trial={trial} />}
            {campaign && !props.campaign && (
                <RoamingCampaign
                    key={[campaign.state, campaign.baseline].join('-')}
                    campaign={campaign}
                    controls={controls}
                />
            )}
            {detailDigest ? (
                <SelectedSnapshot key={detailDigest} digest={detailDigest} {...props} />
            ) : (
                snapshot && <Snapshot snapshot={snapshot} {...props} />
            )}
        </section>
    );
}
