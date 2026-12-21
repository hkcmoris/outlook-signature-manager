import { doesNotMatch, match, ok, strictEqual, throws } from 'node:assert/strict';
import { test } from 'node:test';
import { PF_HTML, PF_URL, PILOT_EMAIL } from '@outlook-signature-manager/shared';
import { original, Problem, roamingPreview } from '../src/signatures/html.js';

function publishPreview(newHtml: string) {
    return original(
        PILOT_EMAIL,
        { name: 'Test', newHtml, replyHtml: null, source: 'edit' },
        '2026-12-17T00:00:00Z',
    ).newPreview;
}

void test('archived PF can contain large embedded raster images and still show formatted text', () => {
    const data = 'AAAA'.repeat(78_000);
    const large = `<img src="data:image/png;base64,\r\n${data}" width="600">`;
    const clean = roamingPreview(
        '<div data-hagemann-pf="2026"><p style="color:#334455">Přání</p>' +
            large +
            '<img src="data:image/jpeg;base64,ABCD"><img src="data:image/gif;base64,EFGH"></div>',
    );
    ok(clean.includes('data:image/png;base64,' + data));
    match(clean, /<p style="color:#334455">Přání<\/p>/);
    match(clean, /data:image\/jpeg;base64,ABCD/);
    match(clean, /data:image\/gif;base64,EFGH/);
    doesNotMatch(clean, /data-hagemann-pf/i);
    throws(() => publishPreview(large), Problem);
    throws(() => publishPreview(PF_HTML), Problem);
});

void test('only archived Base64 JPG images use the JPEG preview path', () => {
    const jpg = '<img src="data:image/JPG;base64,/9j/ \r\n2Q==" alt="Logo">';
    const jpeg = '<img src="data:image/jpeg;base64,/9j/2Q==" alt="Logo">';
    strictEqual(roamingPreview(jpg), roamingPreview(jpeg));
    match(roamingPreview(jpg), /src="data:image\/jpeg;base64,\/9j\/2Q=="/);
    throws(() => publishPreview(jpg), Problem);
    match(publishPreview(jpeg) ?? '', /src="data:image\/jpeg;base64,/);
    for (const src of [
        'data:image/jpg,/9j/2Q==',
        'data:image/jpg;charset=utf-8;base64,/9j/2Q==',
        'data:image/jpg;base64,/9j/2Q==!',
        'data:image/jpg;base64,',
    ]) {
        strictEqual(roamingPreview('<img src="' + src + '" alt="Logo">'), '<span>Logo</span>');
    }
});

void test('archive strips navigation, active content and unrelated external resources', () => {
    const links =
        '<a href="mailto:user@example.test">E-mail</a><a href="tel:123">Telefon</a>' +
        '<a href="https://example.test/">Web</a><a href="/page">Stránka</a>';
    const image = '<img src="https://example.test/logo.png" alt="Logo">';
    const clean = roamingPreview(
        '<table><tr><td onclick="bad()" style="background:url(https://example.test/track)">' +
            links +
            image +
            '<img src="cid:test"><img src="//example.test/image"><img src="image.png">' +
            '<img src="data:image/svg+xml;base64,YQ=="><img srcset="https://example.test/image">' +
            '<script>bad()</script><iframe src="/page"></iframe></td></tr></table>',
    );
    match(clean, /<table>.*E-mail.*Telefon.*Web.*Stránka.*Logo.*<\/table>/);
    doesNotMatch(clean, /href|src|<img|url\(|example\.test|script|onclick|iframe|bad\(/i);
    const publishing = publishPreview(links + image);
    ok(publishing?.includes('href="mailto:user@example.test"'));
    ok(publishing?.includes('src="https://example.test/logo.png"'));
    throws(() => publishPreview('<img src="cid:test">'), Problem);
});

void test('image-only archives show escaped alternate text or omit the empty preview', () => {
    strictEqual(roamingPreview('<div><img src="https://example.test/image"></div>'), '');
    strictEqual(
        roamingPreview('<img src="https://example.test/image" alt="&lt;b&gt;Logo&lt;/b&gt;">'),
        '<span>&lt;b&gt;Logo&lt;/b&gt;</span>',
    );
    match(roamingPreview('<img src="data:image/png;base64,AAAA">'), /<img /);
});

void test('an archived PF keeps its actual GIF after Outlook removes the campaign marker', () => {
    const outlook =
        '<p>Osobní podpis</p><div><img alt="PF HAGEMANN 2027" src="' +
        PF_URL +
        '" srcset="https://example.test/other" onerror="bad()"></div>';
    const clean = roamingPreview(outlook);
    strictEqual(clean, '<p>Osobní podpis</p>' + roamingPreview(PF_HTML));
    ok(clean.includes(`<img src="${PF_URL}" width="600" height="240" alt="PF HAGEMANN 2027"`));
    strictEqual(clean.match(/<img /g)?.length, 1);
    doesNotMatch(clean, /srcset|onerror|example\.test/);
    throws(() => publishPreview(outlook), Problem);
});

void test('a name, matching alt text or lookalike URL cannot load a remote image', () => {
    for (const url of [
        PF_URL + '?user=123',
        PF_URL + '#test',
        PF_URL + '.png',
        'http://hagemann.cz/pf/pf.gif',
        'https://hagemann.cz.example.test/pf/pf.gif',
        'https://hagemann.cz@other.example/pf/pf.gif',
        'https://hagemann.cz/pf/other.gif',
        'https://hagemann.cz/pf/%70f.gif',
        '//hagemann.cz/pf/pf.gif',
    ]) {
        strictEqual(
            roamingPreview(`<img src="${url}" alt="PF HAGEMANN 2027">`),
            '<span>PF HAGEMANN 2027</span>',
        );
    }
});
