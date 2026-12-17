import { lstatSync, mkdirSync, mkdtempSync, readFileSync, writeFileSync } from 'node:fs';
import { dirname, join, relative } from 'node:path';
import { fileURLToPath } from 'node:url';
import { build } from 'esbuild';

const root = fileURLToPath(new URL('../', import.meta.url));
const client = join(root, 'apps/client/dist');
const entry = join(root, 'apps/server/dist/admin/index.js');

function readAsset(name) {
    const file = join(client, name);
    if (!lstatSync(file).isFile()) throw new Error('Invalid client asset: ' + name);
    return readFileSync(file);
}

// Use only the files referenced by this Vite build. Ignore previous hashes and source maps.
const index = readAsset('index.html');
const assets = [...index.toString('utf8').matchAll(/(?:src|href)="\/assets\/([^"]+)"/g)].map(
    (match) => match[1],
);
const js = assets.find((name) => /^index-[\w-]{8,}\.js$/.test(name));
const css = assets.find((name) => /^index-[\w-]{8,}\.css$/.test(name));
if (!js || !css || assets.length !== 2) throw new Error('Expected one hashed JS and CSS file.');
const script = readAsset('assets/' + js);
if (!script.includes('/auth/session') || !script.includes('/auth/login')) {
    throw new Error('Missing hosted sign-in UI. Rebuild the client first.');
}
const styles = readAsset('assets/' + css);

const result = await build({
    entryPoints: [entry],
    platform: 'node',
    target: 'node24',
    format: 'esm',
    bundle: true,
    write: false,
    banner: {
        js: `import { createRequire } from 'node:module';
const require = createRequire(import.meta.url);
process.env.DOTENV_CONFIG_QUIET = 'true';`,
    },
});
if (result.outputFiles.length !== 1) throw new Error('Expected a standalone admin service.');

for (const dir of [join(root, '.pilot'), join(root, '.pilot/dist')]) {
    const stat = lstatSync(dir, { throwIfNoEntry: false });
    if (!stat) mkdirSync(dir, { mode: 0o700 });
    else if (!stat.isDirectory()) throw new Error('Invalid staging directory.');
}
const stage = mkdtempSync(join(root, '.pilot/dist/admin-'));
function writeArtifact(name, bytes) {
    const file = join(stage, 'service/apps', name);
    mkdirSync(dirname(file), { recursive: true, mode: 0o700 });
    writeFileSync(file, bytes, { flag: 'wx', mode: 0o600 });
}

writeArtifact('server/dist/admin.mjs', result.outputFiles[0].contents);
writeArtifact('client/dist/index.html', index);
writeArtifact('client/dist/assets/' + js, script);
writeArtifact('client/dist/assets/' + css, styles);
// Offline operator tool, never served by the administrator UI or the add-in.
await build({
    entryPoints: [join(root, 'scripts/import-directory.ts')],
    platform: 'node',
    target: 'node24',
    format: 'cjs',
    bundle: true,
    outfile: join(stage, 'import-directory.cjs'),
});
console.log(relative(root, stage));
