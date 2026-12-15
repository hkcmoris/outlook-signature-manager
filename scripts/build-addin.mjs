import { copyFileSync, existsSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';
import { build } from 'esbuild';

const root = new URL('../', import.meta.url);
const source = new URL('apps/server/src/addin/', root);
const output = new URL('apps/server/dist/public/', root);
const env = new URL('.env', root);
if (existsSync(env)) process.loadEnvFile(env);

const origin = process.env.ADDIN_ORIGIN || 'https://localhost:3000';
const clientId = process.env.ADDIN_CLIENT_ID || '00000000-0000-4000-8000-000000000000';
if (!/^https:\/\/[a-z0-9.-]+(:\d+)?$/.test(origin) || new URL(origin).origin !== origin) {
    throw new Error('ADDIN_ORIGIN must be a canonical HTTPS origin without a trailing slash');
}
if (!/^[\da-f]{8}-(?:[\da-f]{4}-){3}[\da-f]{12}$/i.test(clientId)) {
    throw new Error('ADDIN_CLIENT_ID must be a GUID');
}
if (!process.env.ADDIN_CLIENT_ID && new URL(origin).hostname !== 'localhost') {
    throw new Error('Set ADDIN_CLIENT_ID for deployment');
}

mkdirSync(new URL('addin/', output), { recursive: true });
mkdirSync(new URL('.well-known/', output), { recursive: true });
await build({
    entryPoints: [fileURLToPath(new URL('runtime.ts', source))],
    outfile: fileURLToPath(new URL('addin/runtime.js', output)),
    bundle: true,
    format: 'iife',
    target: 'es2016',
    define: { ADDIN_ORIGIN: JSON.stringify(origin) },
});
copyFileSync(new URL('runtime.html', source), new URL('addin/runtime.html', output));
const manifest = readFileSync(new URL('manifest.xml', source), 'utf8')
    .replaceAll('{{origin}}', origin)
    .replaceAll('{{host}}', new URL(origin).host)
    .replaceAll('{{clientId}}', clientId);
writeFileSync(new URL('manifest.xml', output), manifest);
writeFileSync(
    new URL('.well-known/microsoft-officeaddins-allowed.json', output),
    JSON.stringify({ allowed: [`${origin}/addin/runtime.js`] }),
);

// Generate a 64px Office icon without bundling any personal signature assets.
const icon = Buffer.alloc(54 + 64 * 64 * 3);
icon.write('BM');
icon.writeUInt32LE(icon.length, 2);
icon.writeUInt32LE(54, 10);
icon.writeUInt32LE(40, 14);
icon.writeUInt32LE(64, 18);
icon.writeUInt32LE(64, 22);
icon.writeUInt16LE(1, 26);
icon.writeUInt16LE(24, 28);
for (let y = 0; y < 64; y++) {
    for (let x = 0; x < 64; x++) {
        const letter =
            x >= 14 && x < 50 && y >= 12 && y < 52 && (x < 24 || x >= 40 || (y >= 28 && y < 36));
        icon.writeUIntLE(letter ? 0xffffff : 0x13437d, 54 + 3 * (y * 64 + x), 3);
    }
}
writeFileSync(new URL('addin/icon.bmp', output), icon);
