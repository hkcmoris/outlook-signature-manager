import { deepStrictEqual, match, strictEqual } from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { once } from 'node:events';
import { mkdirSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { test } from 'node:test';

import { officeIcon } from '../src/addin/icon.js';
import { createApp } from '../src/app.js';
import { SignatureStore } from '../src/signatures/store.js';

void test('the original 64px bitmap is unchanged and the ribbon declares each real size', () => {
    strictEqual(
        createHash('sha256').update(officeIcon(64)).digest('hex'),
        '80e9473af81bad3e691e811b1c3a7355d56acdc375950cc7feb147483ef77f06',
    );
    const xml = readFileSync(new URL('../src/addin/manifest.xml', import.meta.url), 'utf8');
    match(xml, /<IconUrl DefaultValue="\{\{origin\}\}\/addin\/icon\.bmp"\/>/);
    for (const size of [16, 32, 80]) {
        const resource = `Icon${size}`;
        const url = `{{origin}}/addin/icon.bmp?size=${size}`;
        strictEqual(xml.includes(`<bt:Image size="${size}" resid="${resource}"/>`), true);
        strictEqual(xml.includes(`<bt:Image id="${resource}" DefaultValue="${url}"/>`), true);
    }
});

void test('the read-only add-in serves only the fixed ribbon sizes and the static default', async (t) => {
    const assets = mkdtempSync(join(tmpdir(), 'hagemann-icons-'));
    mkdirSync(join(assets, 'addin'));
    writeFileSync(join(assets, 'addin/icon.bmp'), officeIcon(64));
    const path = join(assets, 'pilot.sqlite');
    new SignatureStore('pilot', path).close();
    const store = new SignatureStore('pilot', path, false, undefined, true);
    const server = createApp(store, undefined, assets).listen(0, '127.0.0.1');
    t.after(async () => {
        server.close();
        await once(server, 'close');
        store.close();
        rmSync(assets, { recursive: true, force: true });
    });
    await once(server, 'listening');
    const address = server.address();
    if (!address || typeof address === 'string') throw new Error('Missing port');
    const endpoint = 'http://127.0.0.1:' + address.port + '/addin/icon.bmp';
    for (const size of [16, 32, 64, 80] as const) {
        const url = size === 64 ? endpoint : endpoint + '?size=' + size;
        const response = await fetch(url);
        strictEqual(response.status, 200);
        strictEqual(response.headers.get('content-type'), 'image/bmp');
        const icon = Buffer.from(await response.arrayBuffer());
        strictEqual(icon.toString('ascii', 0, 2), 'BM');
        strictEqual(icon.readUInt32LE(2), icon.length);
        strictEqual(icon.readUInt32LE(18), size);
        strictEqual(icon.readUInt32LE(22), size);
        strictEqual(icon.readUInt16LE(28), 24);
        const pixel = (x: number, y: number) => icon.readUIntLE(54 + 3 * (y * size + x), 3);
        strictEqual(pixel(0, 0), 0x13437d);
        strictEqual(pixel(size / 2, size / 4), 0x13437d);
        strictEqual(pixel(size / 2, size / 2), 0xffffff);
        strictEqual(pixel(size / 4, size / 4), 0xffffff);
        deepStrictEqual(icon, officeIcon(size));
        const head = await fetch(url, { method: 'HEAD' });
        strictEqual(head.status, 200);
        strictEqual(head.headers.get('content-length'), String(icon.length));
    }
    for (const query of ['0', '64', '16&size=80', '016', '10000000']) {
        strictEqual((await fetch(endpoint + '?size=' + query)).status, 404);
    }
    strictEqual((await fetch(endpoint + '?size=16', { method: 'POST' })).status, 404);
});
