type Callback<T> = (result: { status: string; value: T; error?: { code?: number } } | null) => void;
type LaunchEvent = { completed(): void };
type ComposeType = { composeType: string; coercionType: string };
type Sender = { emailAddress: string };
type SenderMode = 'signature' | 'activity' | 'inactive';

// Keep the runtime independent of the DOM. Classic Outlook loads just one script.
export interface ComposeItem {
    getComposeTypeAsync(callback: Callback<ComposeType>): void;
    from: { getAsync(callback: Callback<Sender>): void };
    body: {
        setSignatureAsync(
            html: string,
            options: { coercionType: 'html' },
            callback: Callback<void>,
        ): void;
    };
}

interface Runtime {
    item(): ComposeItem;
    senderMode?(address: string): SenderMode;
    token(): Promise<string>;
    request(url: string, options: RequestInit): Promise<Response>;
    report?(status: string, token?: string): Promise<void>;
    feedback?(status: string): void;
    origin: string;
}

interface Attempt {
    active(): boolean;
    mode: SenderMode;
    token?: string;
}

function read<T>(run: (callback: Callback<T>) => void): Promise<T> {
    return new Promise((resolve, reject) => {
        run((result) => {
            if (result?.status === 'succeeded') resolve(result.value);
            else
                reject(
                    Object.assign(new Error('Office operation failed'), {
                        code: result?.error?.code,
                    }),
                );
        });
    });
}

async function sender(item: ComposeItem): Promise<string> {
    const from = await read<Sender>((done) => item.from.getAsync(done));
    return from.emailAddress.trim().toLowerCase();
}

async function update(runtime: Runtime, attempt: Attempt): Promise<string> {
    let stage = 'sender';
    try {
        const item = runtime.item();
        const address = await sender(item);
        if (!attempt.active()) return stage;
        if (!address) return stage;
        if (runtime.senderMode) attempt.mode = runtime.senderMode(address);
        if (attempt.mode === 'inactive') return 'inactive';

        stage = 'compose';
        const type = await read<ComposeType>((done) => item.getComposeTypeAsync(done));
        if (!type || !attempt.active()) return stage;
        // A verified launch in plain text is still a launch. Never insert HTML there.
        if (type.coercionType !== 'html' && attempt.mode !== 'activity') return 'format';
        const { composeType } = type;
        if (composeType !== 'newMail' && composeType !== 'reply' && composeType !== 'forward')
            return 'type';
        const mode =
            attempt.mode === 'activity' ? 'activity' : composeType === 'newMail' ? 'new' : 'reply';

        stage = 'sso';
        const token = await runtime.token();
        if (typeof token !== 'string' || !token.trim() || !attempt.active()) return stage;
        if (mode === 'activity') {
            // A profile or From change during SSO invalidates this observation.
            stage = 'sender';
            if (
                (await sender(item)) !== address ||
                !attempt.active() ||
                runtime.senderMode?.(address) !== 'activity'
            )
                return 'changed';
        } else {
            attempt.token = token;
        }

        stage = 'fetch';
        const url = `${runtime.origin}/api/v1/signature?sender=${encodeURIComponent(address)}&mode=${mode}`;
        const response = await runtime.request(url, {
            headers: { Authorization: `Bearer ${token}` },
            credentials: 'omit',
            redirect: 'error',
            cache: 'no-store',
        });
        // An observation can never supply HTML, even if a server returns a signature.
        if (mode === 'activity')
            return response.status === 204 ? 'activity-connected' : 'activity-failed';
        stage = 'response';
        if (response.status === 204) return 'skipped';
        if (response.status !== 200 || !attempt.active()) return stage;
        const data: unknown = await response.json();
        if (!data || typeof data !== 'object' || !('html' in data)) return stage;
        const { html } = data;
        if (typeof html !== 'string' || !html.trim() || html.length > 30_000) return stage;

        // The From field can change during token acquisition or network I/O.
        stage = 'sender';
        if (!attempt.active() || (await sender(item)) !== address || !attempt.active())
            return 'changed';
        stage = 'write';
        await read<void>((done) =>
            item.body.setSignatureAsync(html, { coercionType: 'html' }, done),
        );
        return 'applied-' + mode;
    } catch (error) {
        // Only standard numeric codes are useful. Never forward a provider's error text.
        const code = error && typeof error === 'object' && 'code' in error ? error.code : undefined;
        if (typeof code === 'number' && Number.isInteger(code)) {
            if (stage === 'sso' && code >= 13000 && code <= 13099) return 'sso-' + code;
            if (stage === 'write' && code >= 0 && code <= 99999) return 'write-' + code;
        }
        return stage;
    }
}

export function createHandler(runtime: Runtime, timeoutMs = 4_000): (event: LaunchEvent) => void {
    let generation = 0;
    return (event) => {
        const current = ++generation;
        let completed = false;
        let reportTimer: ReturnType<typeof setTimeout> | undefined;
        const attempt: Attempt = {
            active: () => !completed && current === generation,
            mode: runtime.senderMode ? 'inactive' : 'signature',
        };
        const finish = () => {
            if (completed) return;
            completed = true;
            clearTimeout(timer);
            clearTimeout(reportTimer);
            event.completed();
        };
        const conclude = async (status: string) => {
            if (!attempt.active()) return finish();
            try {
                if (runtime.feedback) runtime.feedback(status);
                else if (attempt.mode === 'signature' && runtime.report) {
                    reportTimer = setTimeout(finish, 300);
                    await runtime.report(status, attempt.token);
                }
            } catch {
                // Diagnostics are best effort and must never prevent event completion.
            } finally {
                finish();
            }
        };
        const timer = setTimeout(() => {
            if (reportTimer === undefined) void conclude('timeout');
            finish();
        }, timeoutMs);
        // Never block send or append to the body on failure. Ignore late responses.
        void update(runtime, attempt).then(conclude, () => conclude('compose'));
    };
}
