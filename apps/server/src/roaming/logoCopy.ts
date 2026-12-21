import { createHash } from 'node:crypto';
import { logoCopyMarkup } from '../signatures/html.js';
import { groupPlan } from './groupWriter.js';
import { pngImage, transparentLogo } from './logoDraft.js';
import type { RoamingData } from './ows.js';
import { PfWriteError } from './pfWriter.js';

const pf = /data-hagemann-pf|\/pf\/(?:pf|sk)\.gif|\bpf(?:\s+hagemann)?\s*(?:20)?\d{2}\b/i;

function check(value: unknown): asserts value {
    if (!value) throw new PfWriteError('conflict');
}

// Inspect Word's fallback even inside conditional comments, before the HTML
// sanitizer discards VML. Reject duplicate attributes and unparsed fragments.
function attributesOf(raw: string): Map<string, string> {
    const attributes = new Map<string, string>();
    const token = /\s+([\w:.-]+)\s*=\s*(?:"([^"]*)"|'([^']*)'|([^\s"'<>=]+))/y;
    const body = raw.trimEnd().replace(/\/$/, '').trimEnd();
    while (token.lastIndex < body.length) {
        const match = token.exec(body);
        check(match);
        const name = match[1].toLowerCase();
        check(!attributes.has(name));
        attributes.set(name, match[2] ?? match[3] ?? match[4]);
    }
    return attributes;
}

// Word's header can reference print resources. Drop the entire header before
// checking visible markup. Never ignore a second logo in that discarded part.
function wordBody(html: string): string {
    if (!/<\/?(?:html|head|body)\b/i.test(html)) return html;
    const start = /<body\b[^<>]*>/i.exec(html);
    const end = /<\/body\s*>\s*(?:<\/html\s*>\s*)?$/i.exec(html);
    check(start && end && start.index < end.index);
    check(html.match(/<body\b/gi)?.length === 1 && html.match(/<\/body\b/gi)?.length === 1);
    check(!/<\s*(?:img|v:imagedata)\b/i.test(html.slice(0, start.index)));
    return html.slice(start.index, end.index);
}

function replaceLogo(html: string, hash: string, png: Buffer, sourceType: 'jpeg' | 'png'): string {
    check(
        !/<(?:svg|source|picture|object|embed|iframe|script|v:fill)\b|\burl\s*\(|\s(?:background|srcset|lowsrc|dynsrc)\s*=/i.test(
            html,
        ),
    );
    const count = html.match(/<\s*(?:img|v:imagedata)\b/gi)?.length;
    check(count && count <= 2);
    const uri = 'data:image/png;base64,' + png.toString('base64');
    let images = 0;
    let vml = 0;
    const replaced = html.replace(
        /<(img|v:imagedata)\b([^<>]*)>/gi,
        (tag: string, kind: string, raw: string) => {
            const attrs = attributesOf(raw);
            const src = attrs.get('src');
            check(
                src &&
                    (sourceType === 'png'
                        ? /^data:image\/png;base64,[a-z\d+/=\s]+$/i
                        : /^data:image\/jpe?g;base64,[a-z\d+/=\s]+$/i
                    ).test(src),
            );
            const encoded = src.slice(src.indexOf(',') + 1).replace(/\s/g, '');
            const bytes = Buffer.from(encoded, 'base64');
            check(bytes.toString('base64') === encoded);
            check(
                sourceType === 'png'
                    ? pngImage(bytes) && !bytes.equals(png)
                    : bytes[0] === 255 && bytes[1] === 216,
            );
            check(createHash('sha256').update(bytes).digest('hex') === hash);
            if (kind.toLowerCase() === 'v:imagedata') {
                vml++;
                check(
                    [...attrs.keys()].every((key) =>
                        ['src', 'o:href', 'o:title', 'title'].includes(key),
                    ),
                );
                const ref = attrs.get('o:href');
                check(ref === undefined || /^cid:\S+$/i.test(ref));
                return '';
            }
            images++;
            // A PNG without either dimension uses its intrinsic display size.
            if (sourceType === 'jpeg' || attrs.has('width') || attrs.has('height')) {
                for (const key of ['width', 'height'])
                    check(/^[1-9]\d{0,3}$/.test(attrs.get(key) ?? ''));
            }
            check(tag.indexOf(src) === tag.lastIndexOf(src));
            return tag.replace(src, uri);
        },
    );
    check(images === 1 && images + vml === count);
    const links = [...html.matchAll(/<a\b([^<>]*)>/gi)].filter((link) =>
        attributesOf(link[1]).has('href'),
    );
    const clean = logoCopyMarkup(replaced);
    check((clean.match(/<a\b[^<>]*?\shref="/gi)?.length ?? 0) === links.length);
    check(clean.match(/<img\b/g)?.length === 1 && clean.includes('<img src="' + uri + '"'));
    check(!/\bcid:|data:image\/jpe?g|<\/?v:/i.test(clean));
    return clean;
}

export function logoCopy(
    original: RoamingData,
    sourceSha256: string,
    png: Buffer,
    sourceType: 'jpeg' | 'png' = 'jpeg',
): RoamingData {
    try {
        check(Buffer.isBuffer(png) && png.length >= 57 && png.length <= 512 * 1024);
        check(sourceType === 'png' ? transparentLogo(png) : pngImage(png));
        check(/^[a-f0-9]{64}$/.test(sourceSha256));
        check(original.newMessage && original.newMessage === original.replyAndForward);
        const source = original.signatures.find((s) => s.name === original.newMessage);
        check(source && ![source.name, source.text, source.html].some((value) => pf.test(value)));
        const name = source.name + ' PNG';
        const html = replaceLogo(wordBody(source.html), sourceSha256, png, sourceType);
        const result = {
            newMessage: name,
            replyAndForward: name,
            signatures: [...original.signatures, { name, html, text: source.text }],
        };
        // Check naming collisions, copy sizes and capacity including the later PF copy.
        check(groupPlan(result).signatures.length === result.signatures.length + 1);
        return result;
    } catch {
        throw new PfWriteError('conflict');
    }
}
