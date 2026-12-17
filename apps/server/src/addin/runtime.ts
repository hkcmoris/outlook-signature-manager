import { FORMS_EMAIL, PILOT_EMAIL } from '@outlook-signature-manager/shared';
import { createHandler, type ComposeItem } from './handler.js';

declare const ADDIN_ORIGIN: string;
declare const Office: {
    onReady(): Promise<{ host: string | null }>;
    context: { mailbox: { item: ComposeItem; userProfile?: { emailAddress?: string } } };
    auth: {
        getAccessToken(options: {
            allowSignInPrompt: boolean;
            allowConsentPrompt: boolean;
        }): Promise<string>;
    };
    actions: { associate(name: string, handler: ReturnType<typeof createHandler>): void };
};

const diagnostic =
    /^(?:applied-new|applied-reply|compose|format|type|sender|sso(?:-130\d{2})?|fetch|response|changed|write(?:-\d{1,5})?|timeout)$/;

function profileAddress(): string {
    return Office.context.mailbox.userProfile?.emailAddress?.trim().toLowerCase() ?? '';
}

function senderMode(address: string): 'signature' | 'activity' | 'inactive' {
    if (address === PILOT_EMAIL || address === FORMS_EMAIL) return 'signature';
    // Observe only the mailbox's own address. The API independently verifies group membership.
    return address === profileAddress() &&
        /^(?=.{1,64}@)[a-z0-9_'-]+(?:\.[a-z0-9_'-]+)*@hagemann\.(?:cz|sk)$/.test(address)
        ? 'activity'
        : 'inactive';
}

const runtime: Parameters<typeof createHandler>[0] = {
    item: () => Office.context.mailbox.item,
    senderMode,
    token: () =>
        Office.auth.getAccessToken({ allowSignInPrompt: false, allowConsentPrompt: false }),
    request: (url, options) => fetch(url + '&launch=auto', options),
    async report(status, token) {
        if (!diagnostic.test(status)) return;
        await fetch(`${ADDIN_ORIGIN}/api/v1/signature?event=${status}`, {
            method: 'GET',
            headers: token ? { Authorization: `Bearer ${token}` } : undefined,
            credentials: 'omit',
            cache: 'no-store',
            redirect: 'error',
        });
    },
    origin: ADDIN_ORIGIN,
};

if (typeof Office !== 'undefined' && typeof Office?.actions?.associate === 'function') {
    const applySignature = createHandler(runtime);
    Office.actions.associate('onNewMessage', applySignature);
    Office.actions.associate('onSenderChanged', applySignature);
}

function describe(status: string): string {
    if (status === 'inactive') return 'Pro tuto schránku zatím není centrální podpis zapnutý.';
    if (status === 'activity-connected')
        return 'Přihlášení přes Office proběhlo. Pro tuto schránku zatím není centrální podpis zapnutý.';
    if (status === 'activity-failed')
        return 'Služba nepotvrdila připojení. Podpis zůstal beze změny.';
    if (status === 'applied-new' || status === 'applied-reply')
        return 'Outlook potvrdil vložení ověřeného podpisu. Zkontrolujte ho ve zprávě.';
    if (status === 'format') return 'Přepněte formát zprávy na HTML.';
    if (status === 'changed')
        return 'Odesílatel se změnil. Zkontrolujte pole Od a zkuste to znovu.';
    if (status === 'sso-13006')
        return 'Office nepotvrdil přihlášení (sso-13006). Zkontrolujte výzvu Microsoftu k jednotnému přihlášení. Pokud se neobjeví, uložte koncept a přihlaste se znovu do Outlooku na webu.';
    if (status.startsWith('sso')) return 'Přihlášení přes Office se nezdařilo (' + status + ').';
    if (status === 'fetch') return 'Služba není dostupná. Zkontrolujte připojení k firemní síti.';
    if (status === 'response' || status === 'skipped')
        return 'Služba nevydala podpis pro zvoleného odesílatele.';
    if (status === 'timeout') return 'Čas vypršel. Zkontrolujte podpis ve zprávě.';
    return 'Outlook nepotvrdil vložení podpisu (' + status + ').';
}

// The hidden web runtime and the compose pane share this file. Opening the pane
// must never trigger a write or acknowledge an automatic launch event.
async function preparePane(): Promise<void> {
    const button = document.querySelector<HTMLButtonElement>('#insert');
    const result = document.querySelector<HTMLElement>('#result');
    if (!button || !result) return;
    try {
        const info = await Office.onReady();
        if (info.host !== 'Outlook' || !Office.context.mailbox.item?.body?.setSignatureAsync) {
            result.textContent = 'Otevřete panel při psaní zprávy v Outlooku.';
            return;
        }
    } catch {
        result.textContent = 'Připojení k Outlooku se nezdařilo.';
        return;
    }
    const profile = profileAddress();
    const checkOnly = senderMode(profile) === 'activity';
    if (checkOnly) {
        const explanation = document.querySelector<HTMLElement>('h1 + p');
        if (explanation)
            explanation.textContent =
                'Ověření připojení doplňku nezmění zprávu ani podpis. Microsoft vás může požádat o potvrzení přihlášení pro účet v poli Od.';
        button.textContent = 'Ověřit připojení';
    }
    // Only an explicit, read-only check can prompt. A later From switch must
    // never turn that check into a signature replacement.
    const manual = createHandler(
        {
            ...runtime,
            senderMode(address) {
                if (!checkOnly) return senderMode(address);
                return address === profile && senderMode(address) === 'activity'
                    ? 'activity'
                    : 'inactive';
            },
            token: () =>
                Office.auth.getAccessToken({
                    allowSignInPrompt: checkOnly,
                    allowConsentPrompt: checkOnly,
                }),
            request: (url, options) => fetch(url + '&launch=manual', options),
            feedback(status) {
                if (checkOnly && status === 'inactive') {
                    result.textContent = 'Zkontrolujte účet v poli Od a znovu otevřete panel.';
                } else if (checkOnly && status === 'timeout') {
                    result.textContent = 'Čas pro přihlášení vypršel. Zkuste ověření znovu.';
                } else {
                    result.textContent = describe(status);
                }
            },
        },
        checkOnly ? 90_000 : undefined,
    );
    result.textContent = checkOnly
        ? 'Pro tuto schránku zatím není centrální podpis zapnutý.'
        : 'Outlook je připojen. Podpis lze vložit ručně.';
    button.disabled = false;
    button.addEventListener('click', () => {
        if (button.disabled) return;
        button.disabled = true;
        result.textContent = checkOnly ? 'Ověřuji přihlášení přes Office…' : 'Načítám podpis…';
        manual({
            completed() {
                button.disabled = false;
            },
        });
    });
}

if (typeof document !== 'undefined') {
    document.addEventListener('DOMContentLoaded', () => void preparePane(), { once: true });
}
