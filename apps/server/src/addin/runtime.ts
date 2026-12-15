import { createHandler, type ComposeItem } from './handler.js';

declare const ADDIN_ORIGIN: string;
declare const Office: {
    context: { mailbox: { item: ComposeItem } };
    auth: {
        getAccessToken(options: {
            allowSignInPrompt: false;
            allowConsentPrompt: false;
        }): Promise<string>;
    };
    actions: { associate(name: string, handler: ReturnType<typeof createHandler>): void };
};

const applySignature = createHandler({
    item: () => Office.context.mailbox.item,
    token: () =>
        Office.auth.getAccessToken({ allowSignInPrompt: false, allowConsentPrompt: false }),
    request: (url, options) => fetch(url, options),
    origin: ADDIN_ORIGIN,
});

Office.actions.associate('onNewMessage', applySignature);
Office.actions.associate('onSenderChanged', applySignature);
