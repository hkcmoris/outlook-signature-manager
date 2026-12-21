import { createHash } from 'node:crypto';
import { lstatSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { inflateSync } from 'node:zlib';
import type { GroupPfPreview, RoamingSnapshot } from '@outlook-signature-manager/shared';

const hash = /^[a-f0-9]{64}$/;
const maxPng = 512 * 1024;
const header = Buffer.from('89504e470d0a1a0a0000000d49484452', 'hex');
const end = Buffer.from('0000000049454e44ae426082', 'hex');

export function pngImage(bytes: Buffer): boolean {
    return (
        bytes.length >= 57 &&
        bytes.subarray(0, header.length).equals(header) &&
        bytes.subarray(-end.length).equals(end) &&
        [bytes.readUInt32BE(16), bytes.readUInt32BE(20)].every((n) => n > 0 && n <= 4096)
    );
}

// The replacement for a PNG logo must have real transparency. Support only
// non-interlaced, 8-bit grey+alpha and RGBA images with a bounded decoded size.
export function transparentLogo(bytes: Buffer): boolean {
    if (!pngImage(bytes) || bytes[24] !== 8 || ![4, 6].includes(bytes[25]) || bytes[28] !== 0)
        return false;
    const pixel = bytes[25] === 6 ? 4 : 2;
    const stride = bytes.readUInt32BE(16) * pixel + 1;
    const size = stride * bytes.readUInt32BE(20);
    if (size > 4 * 1024 * 1024) return false;
    const chunks: Buffer[] = [];
    for (let i = 33; i < bytes.length - end.length;) {
        const length = bytes.readUInt32BE(i);
        if (i + 12 + length > bytes.length - end.length) return false;
        if (bytes.toString('ascii', i + 4, i + 8) === 'IDAT')
            chunks.push(bytes.subarray(i + 8, i + 8 + length));
        i += 12 + length;
    }
    const data = inflateSync(Buffer.concat(chunks), { maxOutputLength: size });
    if (data.length !== size) return false;
    // Until the first nonopaque pixel all prior alpha samples are 255.
    // Compare the filtered alpha byte with the one an opaque pixel would have.
    for (let row = 0; row < size; row += stride) {
        const filter = data[row];
        if (filter > 4) return false;
        for (let x = pixel; x < stride; x += pixel) {
            const left = x === pixel ? 0 : 255;
            const up = row === 0 ? 0 : 255;
            const prediction = [0, left, up, (left + up) >> 1, left || up][filter];
            if (data[row + x] !== 255 - prediction) return true;
        }
    }
    return false;
}

interface LogoDraft {
    sourceType: 'jpeg' | 'png';
    sourceSha256: string;
    pngBase64: string;
}

export function readLogoDraft(roster: string, digest: string): LogoDraft | undefined {
    if (!hash.test(digest)) return;
    try {
        const path = join(roster, 'logo-draft-' + digest + '.json');
        const file = lstatSync(path, { throwIfNoEntry: false });
        if (!file?.isFile() || file.size > 1024 * 1024) return;
        const raw: unknown = JSON.parse(readFileSync(path, 'utf8').replace(/^\uFEFF/, ''));
        if (!raw || typeof raw !== 'object' || Object.keys(raw).length !== 2) return;
        const { jpegSha256, sourcePngSha256, pngBase64 } = raw as Record<string, unknown>;
        const sourceType = sourcePngSha256 === undefined ? 'jpeg' : 'png';
        const sourceSha256 = sourceType === 'jpeg' ? jpegSha256 : sourcePngSha256;
        if (typeof sourceSha256 !== 'string' || !hash.test(sourceSha256)) return;
        if (typeof pngBase64 !== 'string' || pngBase64.length > Math.ceil(maxPng / 3) * 4) return;
        const bytes = Buffer.from(pngBase64, 'base64');
        if (bytes.length > maxPng || bytes.toString('base64') !== pngBase64 || !pngImage(bytes))
            return;
        if (
            sourceType === 'png' &&
            (!transparentLogo(bytes) ||
                createHash('sha256').update(bytes).digest('hex') === sourceSha256)
        )
            return;
        return { sourceType, sourceSha256, pngBase64 };
    } catch {
        return;
    }
}

// Only consume the sanitizer's serialized <img> tags. Never edit a mailbox or a PF plan.
export function logoDraft(roster: string, original: RoamingSnapshot): GroupPfPreview['logoDraft'] {
    const source = readLogoDraft(roster, original.digest);
    if (!source) return;
    const { sourceType, sourceSha256, pngBase64 } = source;
    try {
        const draft: NonNullable<GroupPfPreview['logoDraft']> = {};
        for (const mode of ['newMessage', 'replyAndForward'] as const) {
            if (!original[mode]) continue;
            const html = original.signatures.find((s) => s.name === original[mode])?.preview;
            if (!html) continue;
            if (sourceType === 'png' && html.match(/<img\b/gi)?.length !== 1) return;
            let size = html.length;
            const preview = html.replace(
                /(<img\b[^>]*?\ssrc=")data:image\/(jpeg|png);base64,([a-z0-9+/]+={0,2})"/gi,
                (tag: string, prefix: string, mime: string, encoded: string) => {
                    if (mime.toLowerCase() !== sourceType) return tag;
                    const bytes = Buffer.from(encoded, 'base64');
                    if (
                        sourceType === 'png' &&
                        (!pngImage(bytes) || bytes.toString('base64') !== encoded)
                    )
                        return tag;
                    if (createHash('sha256').update(bytes).digest('hex') !== sourceSha256)
                        return tag;
                    // Bound expansion even if a small source image appears many times.
                    size += pngBase64.length - encoded.length;
                    if (size > 2 * 1024 * 1024) throw new Error('Logo draft too large');
                    return prefix + 'data:image/png;base64,' + pngBase64 + '"';
                },
            );
            if (preview !== html) draft[mode] = preview;
        }
        return Object.keys(draft).length ? draft : undefined;
    } catch {
        // A missing, partial or unreadable optional draft must not affect regular previews.
        return;
    }
}
