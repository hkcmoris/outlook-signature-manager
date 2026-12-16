import { createHash } from 'node:crypto';
import { appendFileSync } from 'node:fs';
import { get } from 'node:https';

// No Office sign-in or synthetic add-in activity. Never log response bodies
// except for explicitly recognized numeric counters from the local adapter.
function read(url: string, address: string): Promise<Buffer> {
    return new Promise((resolve, reject) => {
        const request = get(url, { family: 4, signal: AbortSignal.timeout(10_000) }, (response) => {
            response.on('error', reject);
            if (response.statusCode !== 200 || response.socket.remoteAddress !== address) {
                response.destroy();
                reject(new Error('Unexpected endpoint'));
                return;
            }
            const chunks: Buffer[] = [];
            let size = 0;
            response.on('data', (chunk: Buffer) => {
                size += chunk.length;
                if (size > 64 * 1024) response.destroy(new Error('Oversize response'));
                else chunks.push(chunk);
            });
            response.on('end', () => resolve(Buffer.concat(chunks)));
        });
        request.on('error', reject);
    });
}

const pattern =
    /^HTML=\d+ JS=\d+ Signature=(\d+) Denied=\d+ Skipped=\d+ Failed=\d+ applied-new=(\d+) applied-reply=(\d+) event-unauthorized=\d+(?: (?:compose|format|type|sender|sso|fetch|response|changed|write|timeout|sso-130[0-9]{2}|write-[0-9]{1,5})=\d+){0,32}$/;

export function reportCounters(body: string): string | null {
    const match = pattern.exec(body);
    if (!match) return null;
    const [raw, issued, created, replies] = match;
    const state = [
        'Od spuštění služby bylo vydáno podpisů (včetně ručních vložení): ' + issued,
        'Potvrzená automatická vložení do nových zpráv: ' + created,
        'Potvrzená automatická vložení do odpovědí a přeposlání: ' + replies,
    ];
    if (Number(created) && Number(replies))
        state.push('Oba typy hlásí vložení. Vzhled je třeba ověřit v Outlooku.');
    else state.push('Automatické vložení obou variant zatím nelze potvrdit.');
    state.push(raw);
    return state.join('\r\n');
}

async function record(): Promise<void> {
    const expected = process.argv[2];
    if (process.env.COMPUTERNAME !== 'WIN-ABRA' || !/^[A-F0-9]{64}$/.test(expected))
        throw new Error('Expected WIN-ABRA and manifest SHA-256');
    const [manifest, counters] = await Promise.allSettled([
        read('https://outlook.hgmann.local/manifest.xml', '192.168.1.13'),
        read('https://win-abra.hgmann.local:3187/pilot-counters', '192.168.1.112'),
    ]);
    const matches =
        manifest.status === 'fulfilled' &&
        createHash('sha256').update(manifest.value).digest('hex').toUpperCase() === expected;
    const counts =
        counters.status === 'fulfilled' ? reportCounters(counters.value.toString('utf8')) : null;
    const timestamp = new Date().toLocaleString('cs-CZ', { timeZone: 'Europe/Prague' });
    const lines = [
        timestamp + ' (Praha) – kontrola pilotu HAGEMANN',
        matches
            ? 'Na IIS je očekávaný manifest 1.0.1.0. Doručení do Outlooku tím není ověřeno.'
            : 'Manifest na IIS je nedostupný nebo se změnil.',
        counts ?? 'Čítače služby nelze ověřit.',
        '',
        '',
    ];
    appendFileSync(new URL('kontroly.txt', import.meta.url), lines.join('\r\n'));
    if (!counts || !matches) process.exitCode = 1;
}

if (import.meta.filename === process.argv[1]) await record();
