import { useEffect, useState } from 'react';
import {
    PF_SK_URL,
    PF_URL,
    PILOT_EMAIL,
    type GroupPfPreview,
    type GroupPfRow,
    type RoamingSnapshot,
} from '@outlook-signature-manager/shared';
import { requestGroupPfPreview, type Session } from './adminAuth.js';
import { roamingDocument } from './RoamingSignatures.js';
import { Dialog, prague } from './ui.js';

const defaults = ['newMessage', 'replyAndForward'] as const;
type Mode = (typeof defaults)[number];

function chosen(snapshot: RoamingSnapshot, mode: Mode) {
    return snapshot.signatures.find((signature) => signature.name === snapshot[mode]);
}

export function canReview(row: GroupPfRow, { original, planned }: GroupPfPreview): boolean {
    if (
        !planned ||
        original.digest !== row.digest ||
        planned.digest !== original.digest ||
        !defaults.some((key) => original[key])
    )
        return false;
    const url = row.variant === 'sk' ? PF_SK_URL : PF_URL;
    return defaults.every((key) => {
        if (row.email === PILOT_EMAIL && original[key] !== 'OM') return false;
        if (original[key] === '') return planned[key] === '';
        const html = chosen(planned, key)?.preview;
        return (
            !!chosen(original, key)?.preview &&
            planned[key] !== original[key] &&
            !!html?.includes(`<img src="${url}"`) &&
            html.split(/\/pf\/(?:pf|sk)\.gif/i).length === 2
        );
    });
}

function Frame({
    snapshot,
    mode,
    title,
    compareLogo,
    draft,
}: {
    snapshot: RoamingSnapshot;
    mode: Mode;
    title: string;
    compareLogo?: boolean;
    draft?: string;
}) {
    const signature = chosen(snapshot, mode);
    const preview = draft ?? signature?.preview;
    return (
        <section className="min-w-0 space-y-2">
            <h4 className="font-semibold">
                {title} · {snapshot[mode] || 'Bez podpisu'}
            </h4>
            {signature && draft === undefined && (
                <p className="muted">
                    {signature.formats
                        .map((format) => ({ htm: 'HTML', txt: 'Prostý text', rtf: 'RTF' })[format])
                        .join(' · ')}
                </p>
            )}
            {signature && draft !== undefined && <p className="muted">Pouze návrh · HTML</p>}
            {!snapshot[mode] ? (
                <p className="muted">Vypnuto</p>
            ) : preview ? (
                <iframe
                    title={title + ' · ' + snapshot[mode]}
                    sandbox=""
                    referrerPolicy="no-referrer"
                    srcDoc={roamingDocument(preview)}
                    className={`h-[min(580px,60dvh)] w-full rounded-lg border border-slate-200 ${compareLogo ? 'bg-blue-100' : ''}`}
                />
            ) : (
                <p className="warning">
                    {draft === undefined
                        ? 'Náhled není k dispozici.'
                        : 'Pro tento podpis není návrh loga k dispozici.'}
                </p>
            )}
        </section>
    );
}

interface Controls {
    row: GroupPfRow;
    showDraft: boolean;
    setShowDraft: (show: boolean) => void;
    onReviewed: () => void;
}

export function PreviewPairs({ controls, ...result }: GroupPfPreview & { controls?: Controls }) {
    const { original, planned, reason, logoDraft } = result;
    function draftFor(mode: Mode) {
        const html = logoDraft?.[mode];
        return original[mode] && typeof html === 'string' && !/\/pf\/(?:pf|sk)\.gif/i.test(html)
            ? html.trim()
            : '';
    }
    const hasDraft = defaults.some(draftFor);
    const showDraft = controls?.showDraft === true;
    const same =
        original.newMessage === original.replyAndForward &&
        (showDraft
            ? draftFor('newMessage') === draftFor('replyAndForward')
            : !planned || planned.newMessage === planned.replyAndForward);
    return (
        <div className="space-y-4">
            {controls && (hasDraft || showDraft) && (
                <div
                    role="group"
                    aria-label="Porovnat s původním podpisem"
                    className="flex flex-wrap gap-2"
                >
                    <button
                        type="button"
                        className={showDraft ? 'secondary' : 'primary'}
                        aria-pressed={!showDraft}
                        onClick={() => controls.setShowDraft(false)}
                    >
                        PF 2027
                    </button>
                    <button
                        type="button"
                        className={showDraft ? 'primary' : 'secondary'}
                        aria-pressed={showDraft}
                        onClick={() => controls.setShowDraft(true)}
                    >
                        Návrh s průhledným logem
                    </button>
                </div>
            )}
            {showDraft && (
                <p className="notice" role="status">
                    <strong>Pouze návrh mimo kampaň.</strong> Modré pozadí usnadňuje porovnání loga.
                    V Outlooku se nic nemění. Pro potvrzení kontroly se vraťte na PF 2027.
                </p>
            )}
            <p className="muted">
                {original.createdAt && <>Záloha z {prague(original.createdAt)} · </>}
                Odkazy jsou vypnuté. Načítají se pouze firemní PF a vložené obrázky.
            </p>
            {!showDraft && reason && <p className="warning">{reason}</p>}
            {!showDraft &&
                planned &&
                defaults.some((mode) => chosen(original, mode)?.formats.includes('rtf')) && (
                    <p className="warning">
                        Původní podpis včetně RTF zůstane beze změny. Kopie obsahuje HTML a prostý
                        text. Obrázek PF se zobrazí jen v HTML.
                    </p>
                )}
            {defaults.map((mode) => {
                if (same && mode === 'replyAndForward') return null;
                return (
                    <section key={mode} className="space-y-2">
                        <h3 className="font-semibold text-blue-900">
                            {same
                                ? 'Nové zprávy, odpovědi a přeposílání'
                                : mode === 'newMessage'
                                  ? 'Nové zprávy'
                                  : 'Odpovědi a přeposílání'}
                        </h3>
                        <div className="grid gap-4 md:grid-cols-2">
                            <Frame
                                snapshot={original}
                                mode={mode}
                                title="Původní podpis"
                                compareLogo={showDraft}
                            />
                            {showDraft ? (
                                <Frame
                                    snapshot={original}
                                    mode={mode}
                                    title="Návrh s průhledným logem"
                                    compareLogo
                                    draft={draftFor(mode)}
                                />
                            ) : (
                                planned && (
                                    <Frame snapshot={planned} mode={mode} title="Během kampaně" />
                                )
                            )}
                        </div>
                    </section>
                );
            })}
            {controls &&
                !showDraft &&
                (canReview(controls.row, result) ? (
                    <div className="flex flex-wrap items-center justify-between gap-2">
                        <p className="muted">
                            Výběr nic nemění v Outlooku. Zálohy potvrdíte společně v přehledu.
                        </p>
                        <button className="primary" type="button" onClick={controls.onReviewed}>
                            Potvrdit kontrolu a vybrat
                        </button>
                    </div>
                ) : (
                    <p className="warning">
                        Tuto zálohu nyní nelze ověřit. Zkontrolujte oba podpisy a nastavení v
                        Outlooku.
                    </p>
                ))}
        </div>
    );
}

interface Props {
    row: GroupPfRow;
    onSessionLost?: (session: Session) => void;
    onClose: () => void;
    onReviewed: () => void;
}

export function ReviewGroupPf({ row, onSessionLost, onClose, onReviewed }: Props) {
    const [result, setResult] = useState<GroupPfPreview | 'error'>();
    const [showDraft, setShowDraft] = useState(false);
    useEffect(() => {
        const { digest } = row;
        if (!digest) return;
        const controller = new AbortController();
        const { signal } = controller;
        void requestGroupPfPreview(digest, signal, onSessionLost)
            .then((preview) => {
                if (!signal.aborted) setResult(preview);
            })
            .catch(() => {
                if (!signal.aborted) setResult('error');
            });
        return () => controller.abort();
    }, [row.digest, onSessionLost]);
    return (
        <Dialog title="Kontrola podpisů" onClose={onClose}>
            <div className="group-pf-preview space-y-4 wrap-anywhere">
                <p className="font-semibold">
                    {row.email} · {row.variant === 'sk' ? 'Slovenské PF' : 'České PF'}
                </p>
                {!showDraft && row.email === PILOT_EMAIL && (
                    <p className="notice">
                        Přechod z doplňku počítá s původním podpisem OM pro obě volby. Verze 3 a
                        PF26 zůstanou beze změny.
                    </p>
                )}
                {!result ? (
                    <p role="status">Načítám náhledy…</p>
                ) : result === 'error' ? (
                    <p role="alert">
                        Náhled se nepodařilo načíst. Obnovte přehled a zkontrolujte aktuální zálohu.
                    </p>
                ) : (
                    <PreviewPairs
                        {...result}
                        controls={{ row, showDraft, setShowDraft, onReviewed }}
                    />
                )}
            </div>
        </Dialog>
    );
}
