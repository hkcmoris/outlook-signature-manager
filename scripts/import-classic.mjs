import { createHash } from 'node:crypto';
import { lstatSync, mkdirSync, readdirSync, readFileSync, writeFileSync } from 'node:fs';
import { dirname, isAbsolute, join } from 'node:path';

const email = 'ondrej.moravec@hagemann.cz';
const name = 'OM';
const base = `${name} (${email})`;
const exclusive = { flag: 'wx', mode: 0o600 };

// Keep native error messages, paths and API responses out of terminal logs.
class ImportError extends Error {}

function localRoot(variable) {
    const root = process.env[variable];
    if (!root || !isAbsolute(root) || (process.platform === 'win32' && !/^[a-z]:\\/i.test(root))) {
        throw new ImportError(`Chybí místní cesta ${variable}.`);
    }
    return root;
}

function checkDirectory(dir, create = false) {
    const parent = dirname(dir);
    if (parent !== dir) checkDirectory(parent, create);
    const info = lstatSync(dir, { throwIfNoEntry: false });
    if (!info && create) {
        mkdirSync(dir, { mode: 0o700 });
    } else if (!info?.isDirectory() || info.isSymbolicLink()) {
        throw new ImportError('Chybí složka nebo cesta vede přes odkaz.');
    }
    if (create && lstatSync(join(dir, '.git'), { throwIfNoEntry: false })) {
        throw new ImportError('Záloha nesmí být v repozitáři.');
    }
}

function backup() {
    const source = join(localRoot('APPDATA'), 'Microsoft', 'Signatures');
    const target = join(
        localRoot('LOCALAPPDATA'),
        'Hagemann',
        'OutlookSignatureManager',
        'originals',
    );
    checkDirectory(source);
    checkDirectory(target, true);
    const createdAt = new Date().toISOString();
    const folder = createdAt.replaceAll(':', '-');
    const destination = join(target, folder);
    mkdirSync(destination, { mode: 0o700 });

    const files = [];
    function copy(path, optional = false) {
        const from = join(source, path);
        const to = join(destination, path);
        const info = lstatSync(from, { throwIfNoEntry: false });
        if (!info && optional) return;
        if (!info || info.isSymbolicLink())
            throw new ImportError('Chybí soubor nebo obsahuje odkaz.');
        if (info.isDirectory() && !path.startsWith(base + '.')) {
            mkdirSync(to, { mode: 0o700 });
            for (const child of readdirSync(from)) copy(join(path, child));
            return;
        }
        if (!info.isFile() || info.nlink !== 1) throw new ImportError('Neplatný soubor v podpisu.');
        const bytes = readFileSync(from);
        writeFileSync(to, bytes, exclusive);
        const sha256 = createHash('sha256').update(bytes).digest('hex');
        files.push({ path, bytes: bytes.length, sha256 });
        return bytes;
    }

    const html = copy(base + '.htm');
    for (const suffix of ['.txt', '.rtf', '_soubory']) copy(base + suffix, true);
    const manifest = { createdAt, email, name, source: 'classic', files };
    writeFileSync(join(destination, 'manifest.json'), JSON.stringify(manifest, null, 2), exclusive);
    console.log(`Záloha dokončena. Složka ${folder}, souborů ${files.length}.`);
    return new TextDecoder('windows-1250', { fatal: true }).decode(html);
}

async function request(path, body) {
    const response = await fetch('http://127.0.0.1:3000/api/v1/' + path, {
        method: body ? 'POST' : 'GET',
        headers: { 'X-Signature-Admin': '1', 'Content-Type': 'application/json' },
        body: JSON.stringify(body),
        redirect: 'error',
        signal: AbortSignal.timeout(15000),
    });
    if (!response.ok) throw new ImportError(`Místní server vrátil HTTP ${response.status}.`);
    return response.json();
}

async function run() {
    const dashboard = await request('dashboard');
    const account = dashboard.accounts.find((item) => item.email === email);
    if (dashboard.mode !== 'pilot' || !account || !Number.isSafeInteger(dashboard.revision)) {
        throw new ImportError('Ověřte pilotní režim a účet na místním serveru.');
    }
    if (account.versions.some((version) => version.source === 'classic')) {
        console.log('Import z klasického Outlooku už existuje. Beze změny.');
        return;
    }

    const html = backup();
    await request('accounts/' + encodeURIComponent(email) + '/versions', {
        source: 'classic',
        name,
        newHtml: html,
        replyHtml: html,
        revision: dashboard.revision,
    });
    console.log('Verze čeká na kontrolu obou variant v administraci.');
}

try {
    await run();
} catch (error) {
    console.error(
        error instanceof ImportError
            ? error.message
            : 'Zkontrolujte server a místní soubory podpisu.',
    );
    process.exitCode = 1;
}
