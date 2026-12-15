/// <reference types="node" />
import { strictEqual, throws } from 'node:assert/strict';
import { test } from 'node:test';
import { decodeHtml, embedImages } from './signatureImport.js';

void test('HTML import preserves Czech UTF-8 and classic Outlook Windows-1250', () => {
    const sample = '<b>Řehoř Černý</b>';
    strictEqual(decodeHtml(new TextEncoder().encode(sample).buffer), sample);
    const header = '<meta content="text/html; charset=windows-1250">';
    const encoded = [0xd8, 0x65, 0x68, 0x6f, 0xf8];
    strictEqual(
        decodeHtml(new Uint8Array([...new TextEncoder().encode(header), ...encoded]).buffer),
        header + 'Řehoř',
    );
    strictEqual(decodeHtml(new Uint8Array(encoded).buffer), 'Řehoř');
});

void test('local images are embedded without modifying links, HTTPS images or embedded data', () => {
    const img = 'data:image/png;base64,abc=';
    const other =
        '<a href="mailto:test@example.test"><img src="https://example.test/mark.png"></a>' +
        '<img src="data:image/gif;base64,xyz=">';
    const html = '<img width="80" src="OM_soubory/Logo%201.PNG"><IMG SRC=temp/mark.png>' + other;
    strictEqual(
        embedImages(
            html,
            new Map([
                ['logo 1.png', img],
                ['mark.png', img],
            ]),
        ),
        '<img width="80" src="' + img + '"><IMG SRC="' + img + '">' + other,
    );
});

void test('unresolved local images require an attachment before import', () => {
    throws(() => embedImages('<img src="OM_soubory/chybi.png">', new Map()), /chybi\.png/);
});
