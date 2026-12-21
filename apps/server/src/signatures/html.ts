import { createHash, randomUUID } from 'node:crypto';
import {
    PF_HTML,
    PF_SK_URL,
    PF_URL,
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

function sanitizePreview(html: string, mode: 'publish' | 'archive' | 'logo'): string {
    return sanitize(html, {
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
            a: mode === 'archive' ? [] : ['href'],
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
                // Outlook emits zero margins in mixed units such as "0px 0cm".
                margin: [/^[\d .pxt%]+$/, /^0(?:cm|px)?(?: 0(?:cm|px)?){0,3}$/],
                'text-indent': [/^0(?:px|cm)?$/],
                'border-collapse': [/^collapse$/],
                border: [/^0$/],
                display: [/^(?:inline|block|inline-block)$/],
            },
        },
        transformTags: {
            a(tagName, attribs) {
                const url = attribs.href;
                if (
                    mode === 'logo' &&
                    url !== undefined &&
                    (!/^(?:https?:\/\/|mailto:|tel:)\S+$/i.test(url) ||
                        !URL.canParse(url) ||
                        new URL(url).username ||
                        new URL(url).password)
                )
                    throw new Problem(422, 'Neplatný odkaz v podpisu.');
                return { tagName, attribs };
            },
            img(tagName, attribs): sanitize.Tag {
                if (mode === 'logo') {
                    if (!/^data:image\/png;base64,[a-z\d+/]+={0,2}$/i.test(attribs.src ?? ''))
                        throw new Problem(422, 'Chybí vložené logo PNG.');
                    // Outlook emits image attributes in this order on read-back.
                    const ordered: Record<string, string> = {};
                    for (const key of ['src', 'width', 'height', 'alt', 'border']) {
                        if (Object.hasOwn(attribs, key)) ordered[key] = attribs[key];
                    }
                    return { tagName, attribs: { ...ordered, ...attribs } };
                }
                const raw = attribs.src?.trim() ?? '';
                const src =
                    mode === 'archive'
                        ? raw.replace(/^data:image\/jpg;base64,/i, 'data:image/jpeg;base64,')
                        : raw;
                if (/^data:image\/(?:jpeg|png|gif);base64,[a-z\d+/=\s]+$/i.test(src)) {
                    attribs.src = src.replace(/\s/g, '');
                } else if (mode === 'archive') {
                    if (src === PF_URL || src === PF_SK_URL) {
                        return {
                            tagName,
                            attribs: {
                                src,
                                width: '600',
                                height: '240',
                                alt: 'PF HAGEMANN 2027',
                            },
                        };
                    }
                    return { tagName: 'span', attribs: {}, text: attribs.alt };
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
                        /\/pf\/(?:pf|sk)\.gif$/i.test(decodeURIPath(url.pathname))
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
}

function hasContent(clean: string): boolean {
    return clean.includes('<img ') || !!clean.replace(/<[^>]*>|&nbsp;|\s/g, '');
}

// Archive previews never enter the publishing workflow.
export function roamingPreview(html: string): string {
    const clean = sanitizePreview(html, 'archive');
    return hasContent(clean) ? clean : '';
}

// Keep the archive's visible formatting, with the original safe links for Outlook.
export function logoCopyMarkup(html: string): string {
    return sanitizePreview(html, 'logo').replace(/<(img|br|hr)([^<>]*) \/>/gi, '<$1$2>');
}

function preview(html: string | null): string | null {
    if (html === null) return null;
    if (
        !html.trim() ||
        html.includes('\uFFFD') ||
        /data-hagemann-pf|\/pf\/(?:pf|sk)\.gif/i.test(html)
    ) {
        throw new Problem(422, 'Zkontrolujte kódování a vložte samostatný osobní podpis bez PF.');
    }
    const clean = sanitizePreview(html, 'publish');
    if (!hasContent(clean)) {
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
