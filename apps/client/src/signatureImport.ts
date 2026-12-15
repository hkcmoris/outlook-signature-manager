export function decodeHtml(bytes: ArrayBuffer): string {
    const header = new TextDecoder().decode(bytes.slice(0, 2048));
    const charset = header.match(/<meta\b[^>]*charset\s*=\s*["']?([\w-]+)/i)?.[1];
    if (charset) return new TextDecoder(charset).decode(bytes);
    try {
        return new TextDecoder('utf-8', { fatal: true }).decode(bytes);
    } catch {
        // Classic Outlook can export Czech HTML without a charset declaration.
        return new TextDecoder('windows-1250').decode(bytes);
    }
}

export function embedImages(html: string, attachments: Map<string, string>): string {
    // Change only local image references. Avoid parsing raw HTML into a DOM before validation.
    return html.replace(
        /(<img\b[^>]*?\ssrc\s*=\s*)("[^"]*"|'[^']*'|[^\s>]+)/gi,
        (tag: string, prefix: string, source: string) => {
            const path = source.replace(/^['"]|['"]$/g, '');
            if (/^(?:https?:|data:|\/\/)/i.test(path)) return tag;
            const name = decodeURIComponent(path.split(/[\\/]/).at(-1)!).toLowerCase();
            const image = attachments.get(name);
            if (!image) throw new Error('Doplňte obrázek ' + name + ' nebo opravte zdroj v HTML.');
            return prefix + '"' + image + '"';
        },
    );
}

export async function selfContained(html: string, files: File[]): Promise<string> {
    const attachments = new Map<string, string>();
    for (const file of files) {
        const name = file.name.toLowerCase();
        if (attachments.has(name)) throw new Error('Duplicitní název obrázku ' + name);
        const url = await new Promise<string>((resolve, reject) => {
            const reader = new FileReader();
            reader.onload = () => {
                if (typeof reader.result === 'string') resolve(reader.result);
                else reject(new Error('Nelze načíst ' + name));
            };
            reader.onerror = () => reject(new Error('Nelze načíst ' + name));
            reader.readAsDataURL(file);
        });
        attachments.set(name, url);
    }
    return embedImages(html, attachments);
}
