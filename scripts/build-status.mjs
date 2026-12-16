import { mkdirSync, readFileSync, readdirSync, writeFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';
import { build } from 'esbuild';
import { createElement } from 'react';
import { renderToStaticMarkup } from 'react-dom/server';
import { tsImport } from 'tsx/esm/api';

const client = new URL('../apps/client/', import.meta.url);
const assets = new URL('dist/assets/', client);
const styles = readdirSync(assets).filter((file) => /^index-[\w-]+\.css$/.test(file));
if (styles.length !== 1) throw new Error('Run npm run build -w apps/client first.');
const css = readFileSync(new URL(styles[0], assets), 'utf8');
const { ServiceStatus } = await tsImport('../apps/client/src/ServiceStatus.tsx', {
    parentURL: import.meta.url,
    tsconfig: fileURLToPath(new URL('tsconfig.json', client)),
});
const markup = renderToStaticMarkup(createElement(ServiceStatus));
const script = await build({
    entryPoints: [fileURLToPath(new URL('src/statusCheck.ts', client))],
    format: 'iife',
    target: 'es2022',
    minify: true,
    write: false,
});
const output = new URL('../.pilot/dist/', import.meta.url);
mkdirSync(output, { recursive: true });
writeFileSync(
    new URL('status.html', output),
    `<!doctype html>
<html lang="cs"><head>
<meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1">
<meta name="referrer" content="no-referrer"><link rel="icon" href="data:,">
<title>Podpisy v Outlooku | HAGEMANN</title>
<style>${css}</style></head>
<body>${markup}<script>${script.outputFiles[0].text}</script></body></html>`,
);
