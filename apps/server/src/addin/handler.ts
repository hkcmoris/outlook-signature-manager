type Callback<T> = (result: { status: string; value: T }) => void;
type LaunchEvent = { completed(): void };
type ComposeType = { composeType: string; coercionType: string };
type Sender = { emailAddress: string };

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
    token(): Promise<string>;
    request(url: string, options: RequestInit): Promise<Response>;
    origin: string;
}

function read<T>(run: (callback: Callback<T>) => void): Promise<T> {
    return new Promise((resolve, reject) => {
        run((result) => {
            if (result.status === 'succeeded') resolve(result.value);
            else reject(new Error('Office operation failed'));
        });
    });
}

async function sender(item: ComposeItem): Promise<string> {
    const from = await read<Sender>((done) => item.from.getAsync(done));
    return from.emailAddress.trim().toLowerCase();
}

async function update(runtime: Runtime, active: () => boolean): Promise<void> {
    const item = runtime.item();
    const type = await read<ComposeType>((done) => item.getComposeTypeAsync(done));
    if (type.coercionType !== 'html' || !active()) return;

    const { composeType } = type;
    if (composeType !== 'newMail' && composeType !== 'reply' && composeType !== 'forward') return;
    const mode = composeType === 'newMail' ? 'new' : 'reply';
    const address = await sender(item);
    if (!address || !active()) return;
    const token = await runtime.token();
    if (!token || !active()) return;

    const url = `${runtime.origin}/api/v1/signature?sender=${encodeURIComponent(address)}&mode=${mode}`;
    const response = await runtime.request(url, {
        headers: { Authorization: `Bearer ${token}` },
        credentials: 'omit',
        redirect: 'error',
        cache: 'no-store',
    });
    if (response.status !== 200 || !active()) return;
    const data: unknown = await response.json();
    if (!data || typeof data !== 'object' || !('html' in data)) return;
    const { html } = data;
    if (typeof html !== 'string' || !html.trim() || html.length > 30_000) return;

    // The From field can change during token acquisition or network I/O.
    if (!active() || (await sender(item)) !== address || !active()) return;
    await read<void>((done) => item.body.setSignatureAsync(html, { coercionType: 'html' }, done));
}

export function createHandler(runtime: Runtime, timeoutMs = 4_000): (event: LaunchEvent) => void {
    let generation = 0;
    return (event) => {
        const current = ++generation;
        let completed = false;
        const finish = () => {
            if (completed) return;
            completed = true;
            clearTimeout(timer);
            event.completed();
        };
        const timer = setTimeout(finish, timeoutMs);
        // Never block send or append to the body on failure. Ignore late responses.
        void update(runtime, () => !completed && current === generation).then(finish, finish);
    };
}
