import { createHash, randomUUID } from 'node:crypto';
import {
    PF_HTML,
    SOURCES,
    type SignatureInput,
    type SignatureVersion,
} from '@outlook-signature-manager/shared';
import sanitize from 'sanitize-html';

export class Problem extends Error {
    constructor(
        readonly status: number,
        message: string,
    ) {
        super(message);
    }
}

export function inputFrom(body: Record<string, unknown>): SignatureInput {
    const { name, newHtml, replyHtml } = body;
    const source = SOURCES.find((value) => value === body.source);
    if (
        !source ||
        source === 'demo' ||
        typeof name !== 'string' ||
        !name.trim() ||
        name.length > 120 ||
        (typeof newHtml !== 'string' && newHtml !== null) ||
        (typeof replyHtml !== 'string' && replyHtml !== null) ||
        (newHtml === null && replyHtml === null)
    ) {
        throw new Problem(
            422,
            'Zadejte název, zdroj a alespoň jeden podpis. Nepoužívanou variantu vypněte.',
        );
    }
    return { name: name.trim(), source, newHtml, replyHtml };
}

const length = /^(?:0|\d+(?:\.\d+)?(?:px|pt|em|%))$/i;
const color = /^(?:#[a-f\d]{3,8}|[a-z]+|rgba?\([\d.,%\s]+\))$/i;

function preview(html: string | null): string | null {
    if (html === null) return null;
    if (!html.trim() || html.includes('\uFFFD') || /data-hagemann-pf|\/pf\/pf\.gif/i.test(html)) {
        throw new Problem(422, 'Zkontrolujte kódování a vložte samostatný osobní podpis bez PF.');
    }
    const clean = sanitize(html, {
        allowedTags: [
            'a',
            'b',
            'br',
            'div',
            'em',
            'font',
            'i',
            'img',
            'p',
            'span',
            'strong',
            'sup',
            'sub',
            'table',
            'tbody',
            'td',
            'th',
            'thead',
            'tr',
            'u',
            's',
            'hr',
            'ul',
            'li',
            'ol',
        ],
        allowedAttributes: {
            '*': ['style', 'align', 'valign', 'width', 'height', 'title'],
            img: ['src', 'alt', 'border'],
            a: ['href'],
            font: ['size', 'color', 'face'],
            table: ['cellpadding', 'cellspacing', 'border', 'role'],
            td: ['colspan', 'rowspan'],
        },
        allowedSchemes: ['https', 'http', 'mailto', 'tel'],
        allowedSchemesByTag: { img: ['https', 'data'] },
        allowProtocolRelative: false,
        allowedStyles: {
            '*': {
                color: [color],
                'background-color': [color],
                'font-family': [/^[\p{L}\d "'_,.-]+$/u],
                'font-weight': [/^(?:normal|bold|[1-9]00)$/],
                'font-style': [/^(?:normal|italic)$/],
                'font-size': [length],
                'text-decoration': [/^(?:none|underline|line-through)$/],
                'text-align': [/^(?:center|left|right)$/],
                'vertical-align': [/^(?:middle|top|bottom|baseline)$/],
                'line-height': [length, /^\d+(?:\.\d+)?$/],
                width: [length],
                height: [length],
                'margin-top': [length],
                'margin-bottom': [length],
                'margin-left': [length],
                'margin-right': [length],
                padding: [/^[\d .pxt%]+$/],
                margin: [/^[\d .pxt%]+$/],
                'border-collapse': [/^collapse$/],
                border: [/^0$/],
                display: [/^(?:inline|block|inline-block)$/],
            },
        },
        transformTags: {
            img(tagName, attribs) {
                const src = attribs.src?.trim() ?? '';
                if (/^data:image\/(?:jpeg|png|gif);base64,[a-z\d+/=\s]+$/i.test(src)) {
                    attribs.src = src.replace(/\s/g, '');
                } else {
                    if (
                        !/^https:\/\//i.test(src) ||
                        !URL.canParse(src) ||
                        /\.svg(?:$|[?#])/i.test(src)
                    ) {
                        throw new Problem(
                            422,
                            'Obrázky vložte jako PNG, JPEG či GIF nebo použijte adresu HTTPS.',
                        );
                    }
                    const url = new URL(src);
                    if (
                        url.hostname.toLowerCase().replace(/^www\./, '') === 'hagemann.cz' &&
                        /\/pf\/pf\.gif$/i.test(decodeURIPath(url.pathname))
                    ) {
                        throw new Problem(
                            422,
                            'PF přidává kampaň. Odeberte jej z osobního podpisu.',
                        );
                    }
                }
                return { tagName, attribs };
            },
        },
    }).trim();
    if (!clean.replace(/<[^>]*>|&nbsp;|\s/g, '') && !clean.includes('<img ')) {
        throw new Problem(422, 'Po odstranění nepodporovaného obsahu je podpis prázdný.');
    }
    if (clean.length + PF_HTML.length > 30_000) {
        throw new Problem(
            422,
            'Podpis s PF přesahuje limit 30 000 znaků. Zmenšete obrázky nebo použijte HTTPS.',
        );
    }
    return clean;
}

function decodeURIPath(path: string): string {
    try {
        return decodeURIComponent(path);
    } catch {
        throw new Problem(422, 'Neplatná adresa obrázku.');
    }
}

export type Original = Omit<SignatureVersion, 'verifiedAt'>;

export function digest(email: string, version: Omit<Original, 'digest'>): string {
    const { id, createdAt, name, source, newHtml, replyHtml, newPreview, replyPreview } = version;
    return createHash('sha256')
        .update(
            JSON.stringify([
                email,
                id,
                createdAt,
                name,
                source,
                newHtml,
                replyHtml,
                newPreview,
                replyPreview,
            ]),
        )
        .digest('hex');
}

export function original(email: string, input: SignatureInput, now: string): Original {
    const record = {
        ...input,
        id: randomUUID(),
        createdAt: now,
        newPreview: preview(input.newHtml),
        replyPreview: preview(input.replyHtml),
    };
    return { ...record, digest: digest(email, record) };
}
