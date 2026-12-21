import { deepStrictEqual, doesNotMatch, match, ok, strictEqual, throws } from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { test } from 'node:test';
import type { RoamingSnapshot } from '@outlook-signature-manager/shared';
import { groupPlan } from '../src/roaming/groupWriter.js';
import { logoCopy } from '../src/roaming/logoCopy.js';
import { logoDraft, readLogoDraft } from '../src/roaming/logoDraft.js';
import type { RoamingData } from '../src/roaming/ows.js';
import { PfWriteError, sameHtml } from '../src/roaming/pfWriter.js';
import { roamingPreview } from '../src/signatures/html.js';

const png = Buffer.from(
    'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNgYAAAAAMAASsJTYQAAAAASUVORK5CYII=',
    'base64',
);
const uri = 'data:image/png;base64,' + png.toString('base64');
const jpeg = Buffer.from([255, 216, 255, 217]);
const hash = createHash('sha256').update(jpeg).digest('hex');
const source = 'data:image/jpg;base64,' + jpeg.toString('base64');
const vml = '<v:imagedata src="' + source + '" o:href="cid:synthetic"/>';
const image =
    '<img border=0 width=213 height=58\nsrc="' +
    source +
    '" style=\'height:.6in;width:2.2in\'\nalt="Test" v:shapes="synthetic">';
const html = [
    '<html><head><style>.MsoNormal {background:url(ignored.jpg)}</style></head><body>',
    '<p class="MsoNormal" style="color:#123456">Text<br>',
    '<a href="http://example.test/a?x=1&amp;y=2">',
    '<!--[if gte vml 1]><v:shape>' + vml + '</v:shape><![endif]-->',
    '<![if !vml]>' + image + '<![endif]></a>',
    '<a href="mailto:test@example.test">Contact</a></p></body></html>',
].join('');
const original: RoamingData = {
    newMessage: 'Signature',
    replyAndForward: 'Signature',
    signatures: [
        { name: 'Signature', html, text: 'Text\r\nContact', rtf: '{\\rtf1 Original}' },
        { name: 'Old PF 2026', html: '<b>Inactive</b>', text: 'Inactive' },
    ],
};

function fromMarkup(markup: string): RoamingData {
    const data = structuredClone(original);
    data.signatures[0].html = markup;
    return data;
}

function reject(data: RoamingData, expected = hash, bytes = png) {
    throws(
        () => logoCopy(data, expected, bytes),
        (error) => error instanceof PfWriteError && error.message === 'conflict',
    );
}

void test('Word VML and fallback become one visible PNG, preserving original data, safe links and dimensions', () => {
    const baseline = structuredClone(original);
    const copy = logoCopy(original, hash, png);
    deepStrictEqual(original, baseline);
    deepStrictEqual(copy.signatures.slice(0, -1), baseline.signatures);
    strictEqual(copy.newMessage, 'Signature PNG');
    strictEqual(copy.replyAndForward, copy.newMessage);
    const saved = copy.signatures.at(-1)!;
    strictEqual(saved.name, copy.newMessage);
    strictEqual(saved.rtf, undefined);
    strictEqual(saved.text, original.signatures[0].text);
    ok(
        saved.html.includes(
            '<img src="' + uri + '" width="213" height="58" alt="Test" border="0">',
        ),
    );
    match(saved.html, /href="http:\/\/example\.test\/a\?x=1&amp;y=2"/);
    match(saved.html, /href="mailto:test@example\.test"/);
    doesNotMatch(saved.html, /cid:|v:|vml|jpe?g|PF|MsoNormal|\/\s*>/i);
    const visible = roamingPreview(html).replace(
        'border="0" width="213" height="58" src="' + source.replace('jpg', 'jpeg') + '" alt="Test"',
        'src="' + uri + '" width="213" height="58" alt="Test" border="0"',
    );
    strictEqual(roamingPreview(saved.html), visible);
    ok(sameHtml('<div>' + saved.html + '</div>', saved.html));
    const plan = groupPlan(copy);
    strictEqual(plan.newMessage, 'Signature PNG PF 2027');
    ok(plan.signatures.at(-1)?.html.includes(uri));
    deepStrictEqual(logoCopy(original, hash, png), copy);
});

void test('JPEG hashing uses decoded bytes for folded data and mixed-case JPEG MIME', () => {
    const alternate = source.replace('jpg', 'JPEG').replace('/9j/', '/9j/\r\n');
    deepStrictEqual(
        logoCopy(fromMarkup(html.replaceAll(source, alternate)), hash, png).signatures.at(-1),
        logoCopy(original, hash, png).signatures.at(-1),
    );
});

const rgb =
    'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAADElEQVR4nGMQSJgIAAGFAQJPvAKZAAAAAElFTkSuQmCC';
const oldPng = 'data:image/png;base64,' + rgb;
const sourcePngSha256 = createHash('sha256').update(Buffer.from(rgb, 'base64')).digest('hex');
const oldTag = '<img style="max-width:417px" src="' + oldPng + '">';
const pngMarkup = '<p>Text' + oldTag + '<a href="mailto:test@example.test">Contact</a></p>';

void test('Outlook zero paragraph margins survive the logo replacement without enabling arbitrary indents', () => {
    const body = pngMarkup.replace('<p>', '<p style="margin:0px 0cm;text-indent:0px">');
    const replacement = logoCopy(fromMarkup(body), sourcePngSha256, png, 'png').signatures.at(-1)!;
    ok(replacement.html.includes('margin:0px 0cm;text-indent:0px'));
    ok(roamingPreview(body).includes('margin:0px 0cm;text-indent:0px'));
    ok(
        !roamingPreview(body.replace('0cm', '2cm').replace('indent:0px', 'indent:3px')).includes(
            'cm',
        ),
    );
    ok(!roamingPreview(body.replace('indent:0px', 'indent:3px')).includes('text-indent'));
});

void test('a pinned PNG can use natural dimensions or a pair of explicit dimensions, keeping links and original RTF', () => {
    const data = fromMarkup(pngMarkup);
    const before = structuredClone(data);
    const result = logoCopy(data, sourcePngSha256, png, 'png');
    const personal = result.signatures.at(-1)!;
    deepStrictEqual(data, before);
    deepStrictEqual(result.signatures.slice(0, -1), before.signatures);
    strictEqual(
        personal.html,
        '<p>Text<img src="' + uri + '"><a href="mailto:test@example.test">Contact</a></p>',
    );
    strictEqual(personal.text, before.signatures[0].text);
    strictEqual(personal.rtf, undefined);
    strictEqual(result.newMessage, 'Signature PNG');
    strictEqual(result.replyAndForward, result.newMessage);
    const plan = groupPlan(result);
    strictEqual(plan.newMessage, 'Signature PNG PF 2027');
    ok(plan.signatures.at(-1)?.html.startsWith(personal.html));
    const word = fromMarkup(
        html.replaceAll(source, oldPng.replace('png', 'PNG').replace('AAA', 'AA\r\nA')),
    );
    strictEqual(
        logoCopy(word, sourcePngSha256, png, 'png').signatures.at(-1)?.html,
        logoCopy(original, hash, png).signatures.at(-1)?.html,
    );
});

void test('a PNG plan rejects other images, wrong MIME, no-op replacement, partial dimensions and opaque replacements', () => {
    const data = fromMarkup(pngMarkup);
    reject(data, sourcePngSha256);
    for (const markup of [
        pngMarkup + oldTag,
        pngMarkup.replace('image/png', 'image/jpeg'),
        pngMarkup.replace('src=', 'height="31" src='),
        html.replace(source, oldPng),
        html.replaceAll(source, oldPng).replace(oldPng, uri),
    ])
        throws(() => logoCopy(fromMarkup(markup), sourcePngSha256, png, 'png'), PfWriteError);
    throws(() => logoCopy(data, hash, png, 'png'), PfWriteError);
    throws(
        () =>
            logoCopy(
                fromMarkup(pngMarkup.replace(oldPng, uri)),
                createHash('sha256').update(png).digest('hex'),
                png,
                'png',
            ),
        PfWriteError,
    );
    // Two pixels per scanline, all five filter types. Only the last alpha differs.
    const opaque = Buffer.from(
        'iVBORw0KGgoAAAANSUhEUgAAAAIAAAAFCAYAAABvsz2cAAAAJklEQVR4nGOQiM77X8N95z8jl4jcf14BBgYmBihgBhINIAYLTAQA2/QGJSvpSDMAAAAASUVORK5CYII=',
        'base64',
    );
    const transparent = Buffer.from(
        'iVBORw0KGgoAAAANSUhEUgAAAAIAAAAFCAYAAABvsz2cAAAAJ0lEQVR4nGOQiM77X8N95z8jl4jcf14BBgYmBihgBhINIAYLVIARANv1BiarJpynAAAAAElFTkSuQmCC',
        'base64',
    );
    throws(() => logoCopy(data, sourcePngSha256, opaque, 'png'), PfWriteError);
    ok(
        logoCopy(data, sourcePngSha256, transparent, 'png')
            .signatures.at(-1)
            ?.html.includes(transparent.toString('base64')),
    );
});

void test('PNG preview is bound to the exact source type and hash, with no ambiguous draft fallback', (t) => {
    const folder = mkdtempSync(join(tmpdir(), 'logo-preview-'));
    t.after(() => rmSync(folder, { recursive: true, force: true }));
    const signature: RoamingSnapshot = {
        digest: 'c'.repeat(64),
        createdAt: new Date().toISOString(),
        newMessage: 'Signature',
        replyAndForward: 'Signature',
        signatures: [
            {
                name: 'Signature',
                preview: roamingPreview(pngMarkup),
                text: 'Text',
                formats: ['htm', 'txt'],
            },
        ],
    };
    const path = join(folder, 'logo-draft-' + signature.digest + '.json');
    const pngBase64 = png.toString('base64');
    for (const bad of [
        { sourcePngSha256, pngBase64: rgb },
        { sourcePngSha256, pngBase64, jpegSha256: hash },
        { sourcePngSha256: createHash('sha256').update(png).digest('hex'), pngBase64 },
    ]) {
        writeFileSync(path, JSON.stringify(bad));
        strictEqual(readLogoDraft(folder, signature.digest), undefined);
    }
    for (const wrong of [
        { jpegSha256: sourcePngSha256, pngBase64 },
        { sourcePngSha256: hash, pngBase64 },
    ]) {
        writeFileSync(path, JSON.stringify(wrong));
        strictEqual(logoDraft(folder, signature), undefined);
    }
    writeFileSync(path, JSON.stringify({ sourcePngSha256, pngBase64 }));
    const preview = roamingPreview(
        logoCopy(fromMarkup(pngMarkup), sourcePngSha256, png, 'png').signatures.at(-1)!.html,
    );
    deepStrictEqual(logoDraft(folder, signature), {
        newMessage: preview,
        replyAndForward: preview,
    });
    signature.signatures[0].preview += oldTag;
    strictEqual(logoDraft(folder, signature), undefined);
});

void test('a foreign or ambiguous image anywhere, even in a hidden VML branch, fails closed', () => {
    for (const other of [
        'data:image/jpeg;base64,/9j/AA==',
        'cid:other',
        'https://example.test/logo',
        uri,
    ]) {
        reject(fromMarkup(html.replace(vml, vml.replace(source, other))));
        reject(fromMarkup(html.replace(image, image.replace(source, other))));
    }
    for (const malformed of [
        html.replace(image, ''),
        html.replace('width=213', ''),
        html.replace('width=213', 'width=213 width=43'),
        html.replace('border=0', 'src="cid:other"'),
        html.replace('border=0', 'srcset="https://example.test/image"'),
        html.replace('<body>', '<body style="background:url(other.png)">'),
        html.replace('<head>', '<head><img src="cid:ignored">'),
        html.replace('<body>', '<body><body>'),
        html.replace('</body>', ''),
        html.replace('cid:synthetic', 'https://example.test/logo'),
        html.replace(source, source + '!!'),
        html.replace('</body>', '<!--<img src="cid:other">--></body>'),
        html.replace('</body>', '<v:imagedata</body>'),
        html.replace('</body>', image + '</body>'),
        html.replace('<a href=', '<a href="https://example.test/other" href='),
        html.replace('http://example.test', 'javascript:example'),
        html.replace('http://example.test', '//example.test'),
        html.replace('MsoNormal', 'data-hagemann-pf'),
    ])
        reject(fromMarkup(malformed));
});

void test('missing defaults, collisions, untrusted files and insufficient room for PF are conflicts', () => {
    reject({ ...original, newMessage: '', replyAndForward: '' });
    reject({ ...original, newMessage: original.signatures[1].name });
    reject(original, '0'.repeat(64));
    reject(original, hash, Buffer.alloc(100));
    reject(original, hash, Buffer.concat([png, Buffer.alloc(512 * 1024)]));
    for (const name of ['Signature PNG', 'signature png', 'Signature PNG PF 2027']) {
        reject({
            ...original,
            signatures: [...original.signatures, { ...original.signatures[1], name }],
        });
    }
    const full = structuredClone(original);
    for (let count = 2; count < 9; count++)
        full.signatures.push({ ...original.signatures[1], name: 'Inactive ' + count });
    reject(full);
});
