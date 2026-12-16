import { lstatSync, mkdirSync, mkdtempSync, readFileSync, writeFileSync } from 'node:fs';
import { dirname, join, relative } from 'node:path';
import { fileURLToPath } from 'node:url';
import { build } from 'esbuild';

const root = fileURLToPath(new URL('../', import.meta.url));
const compiled = join(root, 'apps/server/dist');
const entry = join(compiled, 'index.js');
if (!readFileSync(entry, 'utf8').includes('ADDIN_ONLY')) {
    throw new Error('Server build lacks ADDIN_ONLY support. Run npm run build first.');
}

// Only these public artifacts leave the build tree. Never copy a .env, database,
// signature backup, admin UI, node_modules tree or a previous staging directory.
const files = [
    'manifest.xml',
    'addin/runtime.html',
    'addin/runtime.js',
    'addin/icon.bmp',
    '.well-known/microsoft-officeaddins-allowed.json',
];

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
process.env.ADDIN_ONLY = 'true';
process.env.SIGNATURE_MODE = 'pilot';`,
    },
});

for (const dir of [join(root, '.pilot'), join(root, '.pilot/dist')]) {
    const stat = lstatSync(dir, { throwIfNoEntry: false });
    if (!stat) mkdirSync(dir, { mode: 0o700 });
    else if (!stat.isDirectory()) throw new Error('Invalid staging directory.');
}
const stage = mkdtempSync(join(root, '.pilot/dist/server-'));
// The bundled module resolves .env and the data exclusion boundary four levels
// above import.meta.url. Express resolves ../dist/public relative to that same URL.
const output = join(stage, 'service/apps/server/dist');
for (const file of files) {
    const source = join(compiled, 'public', file);
    if (!lstatSync(source).isFile()) throw new Error('Invalid add-in file: ' + file);
    const target = join(output, 'public', file);
    mkdirSync(dirname(target), { recursive: true, mode: 0o700 });
    writeFileSync(target, readFileSync(source), { flag: 'wx', mode: 0o600 });
}
writeFileSync(join(output, 'server.mjs'), result.outputFiles[0].contents, {
    flag: 'wx',
    mode: 0o600,
});
console.log(relative(root, stage));
