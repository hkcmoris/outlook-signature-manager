import { createHandler, type ComposeItem } from './handler.js';

declare const ADDIN_ORIGIN: string;
declare const Office: {
    onReady(): Promise<{ host: string | null }>;
    context: { mailbox: { item: ComposeItem } };
    auth: {
        getAccessToken(options: {
            allowSignInPrompt: false;
            allowConsentPrompt: false;
        }): Promise<string>;
    };
    actions: { associate(name: string, handler: ReturnType<typeof createHandler>): void };
};

const diagnostic =
    /^(?:applied-new|applied-reply|compose|format|type|sender|sso(?:-130\d{2})?|fetch|response|changed|write(?:-\d{1,5})?|timeout)$/;

const runtime: Parameters<typeof createHandler>[0] = {
    item: () => Office.context.mailbox.item,
    token: () =>
        Office.auth.getAccessToken({ allowSignInPrompt: false, allowConsentPrompt: false }),
    request: (url, options) => fetch(url, options),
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
    if (status === 'applied-new' || status === 'applied-reply')
        return 'Outlook potvrdil vložení ověřeného podpisu. Zkontrolujte ho ve zprávě.';
    if (status === 'format') return 'Přepněte formát zprávy na HTML.';
    if (status === 'changed')
        return 'Odesílatel se změnil. Zkontrolujte pole Od a zkuste to znovu.';
    if (status.startsWith('sso')) return 'Přihlášení přes Office se nezdařilo (' + status + ').';
    if (status === 'fetch') return 'Služba není dostupná. Zkontrolujte připojení k firemní síti.';
    if (status === 'response') return 'Služba nevydala podpis pro zvoleného odesílatele.';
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
    const insert = createHandler({
        ...runtime,
        report(status) {
            result.textContent = describe(status);
            return Promise.resolve();
        },
    });
    result.textContent = 'Outlook je připojen. Podpis lze vložit ručně.';
    button.disabled = false;
    button.addEventListener('click', () => {
        if (button.disabled) return;
        button.disabled = true;
        result.textContent = 'Načítám podpis…';
        insert({
            completed() {
                button.disabled = false;
            },
        });
    });
}

if (typeof document !== 'undefined') {
    document.addEventListener('DOMContentLoaded', () => void preparePane(), { once: true });
}
