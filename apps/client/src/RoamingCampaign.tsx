import { useState } from 'react';
import {
    LUCIE_EMAIL,
    PF_URL,
    type RoamingSnapshot,
    type RoamingStatus,
} from '@outlook-signature-manager/shared';
import { Dialog, prague } from './ui.js';

type Campaign = NonNullable<RoamingStatus['pfCampaign']>;

export interface CampaignControls {
    busy: boolean;
    submit: (action: 'start-roaming-pf' | 'restore-roaming-pf', digest: string) => void;
}

const messages: Record<Campaign['state'], string> = {
    ready: 'Po potvrzení se „MTZ podpis PF 2027“ nastaví jako výchozí pro nové zprávy, odpovědi a přeposlání.',
    blocked: 'Změna výchozího podpisu je pozastavená.',
    queued: 'Požadavek na změnu čeká na spuštění doplňku.',
    activating: 'Služba ověřuje podpisy a nastavuje obě výchozí volby.',
    active: 'Podpis s PF je výchozí pro nové zprávy, odpovědi i přeposlání.',
    restoring: 'Čeká se na potvrzení návratu k původnímu podpisu.',
    restored:
        'Pro nové zprávy, odpovědi i přeposlání je znovu výchozí „MTZ podpis“. Kopie s PF zůstala uložená.',
    cancelled: 'Požadavek na zapnutí PF byl zrušen.',
    conflict: 'Podpis nebo výchozí volby se mezitím změnily. Zkontrolujte obě volby v Outlooku.',
    error: 'Změnu se nepodařilo potvrdit. Zkontrolujte obě volby v Outlooku.',
    ended: 'Kampaň skončila.',
};

const reasons: Record<string, string> = {
    exchange: 'Nejdřív ověřte výjimku v pravidle Exchange pro Lucii, aby se PF nevložilo dvakrát.',
    permission: 'Chybí oprávnění měnit nastavení Luciiny schránky.',
    backup: 'Zkontrolujte zálohu obou podpisů a obě výchozí volby.',
    membership: 'Ověřte členství Lucie ve skupině Podpisy HAGEMANN.',
    auth: 'Ověřte oprávnění k zápisu a přihlášení Lucie v Outlooku. Pak z této schránky otevřete novou zprávu.',
    retry: 'Služba pokus automaticky zopakuje.',
    manual: 'Automatická obnova už není dostupná. V Outlooku ručně zkontrolujte obě výchozí volby a podle potřeby vraťte „MTZ podpis“.',
};

export function canStart(campaign: Campaign): boolean {
    return (
        campaign.state === 'ready' ||
        (campaign.canRestart === true &&
            (campaign.state === 'restored' || campaign.state === 'cancelled'))
    );
}

export function RoamingCampaign({
    campaign,
    controls,
    snapshot,
}: {
    campaign: Campaign;
    controls?: CampaignControls;
    snapshot?: RoamingSnapshot;
}) {
    const [confirm, setConfirm] = useState(false);
    const { state, endsAt, reason, offline, baseline, exchangeAfter } = campaign;
    const start = canStart(campaign);
    const cancel = state === 'queued';
    const restore = state === 'active' || state === 'activating';
    const digest = start ? snapshot?.digest : baseline;
    const valid = digest && /^[a-f0-9]{64}$/.test(digest);
    const invalidBackup =
        start &&
        (!valid ||
            snapshot?.newMessage !== 'MTZ podpis' ||
            snapshot.replyAndForward !== 'MTZ podpis' ||
            !snapshot.signatures.some((s) => s.name === 'MTZ podpis' && s.preview) ||
            !snapshot.signatures.some(
                (s) =>
                    s.name === 'MTZ podpis PF 2027' && s.preview.includes(`<img src="${PF_URL}"`),
            ));

    const label = start
        ? 'Nastavit PF jako výchozí'
        : cancel
          ? 'Zrušit čekající požadavek'
          : 'Obnovit MTZ podpis nyní';
    const change = start
        ? messages.ready
        : cancel
          ? 'Zrušíte aktivaci PF pouze pro tuto schránku. Pokud už aktivace začala, služba vrátí obě výchozí volby na „MTZ podpis“.'
          : 'Služba vrátí obě výchozí volby na „MTZ podpis“ pouze u této schránky. Kopie s PF zůstane uložená.';
    const activation = (
        <p>
            {exchangeAfter && (
                <>
                    Počkáme na výjimku v Exchange. Změna proběhne nejdříve {prague(exchangeAfter)}{' '}
                    (Praha).{' '}
                </>
            )}
            {cancel
                ? 'Pro aktivaci otevřete v Luciině Outlooku novou zprávu ve firemní síti nebo přes VPN.'
                : 'Změnu provede doplněk při psaní z Luciiny schránky ve firemní síti nebo přes VPN.'}
        </p>
    );
    const schedule = (
        <p>
            Konec kampaně {prague(endsAt)} (Praha).{' '}
            {offline
                ? 'Služba vrátí obě volby na „MTZ podpis“ i při zavřeném Outlooku, pokud zůstane platné přihlášení a oprávnění.'
                : 'Obě volby se vrátí na „MTZ podpis“ až při dalším spuštění doplňku po skončení kampaně.'}
        </p>
    );
    const warning = invalidBackup || reason || ['blocked', 'error', 'conflict'].includes(state);
    const actionable = !invalidBackup && (start || cancel || restore);
    return (
        <div className={warning ? 'warning space-y-2' : 'notice space-y-2'}>
            <h4 className="font-semibold">MTZ podpis PF 2027</h4>
            <p role="status">
                {(!invalidBackup || state !== 'ready') && messages[state]}{' '}
                {reason && Object.hasOwn(reasons, reason) && reasons[reason]}
                {invalidBackup && reasons.backup}
            </p>
            {!invalidBackup && (start || cancel) && activation}
            {actionable && schedule}
            {controls && valid && actionable && (
                <>
                    <button
                        type="button"
                        className={start ? 'primary' : 'secondary'}
                        disabled={controls.busy}
                        onClick={() => setConfirm(true)}
                    >
                        {label}
                    </button>
                    {confirm && (
                        <Dialog title={label} onClose={() => setConfirm(false)}>
                            <div className="space-y-3">
                                <strong>{LUCIE_EMAIL}</strong>
                                <p>{change}</p>
                                {start ? (
                                    activation
                                ) : (
                                    <p className="warning">
                                        Po změně bude Lucie odesílat bez PF i před koncem kampaně.
                                    </p>
                                )}
                                {start && schedule}
                                <div className="flex flex-wrap gap-2">
                                    <button
                                        type="button"
                                        className="primary"
                                        disabled={controls.busy}
                                        onClick={() => {
                                            setConfirm(false);
                                            controls.submit(
                                                start ? 'start-roaming-pf' : 'restore-roaming-pf',
                                                digest,
                                            );
                                        }}
                                    >
                                        Potvrdit změnu
                                    </button>
                                    <button
                                        type="button"
                                        className="secondary"
                                        onClick={() => setConfirm(false)}
                                    >
                                        Zpět
                                    </button>
                                </div>
                            </div>
                        </Dialog>
                    )}
                </>
            )}
        </div>
    );
}
