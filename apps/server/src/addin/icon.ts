// Each supported width gives a four-byte-aligned BMP row without padding.
export function officeIcon(size: 16 | 32 | 64 | 80): Buffer {
    const icon = Buffer.alloc(54 + size * size * 3);
    icon.write('BM');
    icon.writeUInt32LE(icon.length, 2);
    icon.writeUInt32LE(54, 10);
    icon.writeUInt32LE(40, 14);
    icon.writeUInt32LE(size, 18);
    icon.writeUInt32LE(size, 22);
    icon.writeUInt16LE(1, 26);
    icon.writeUInt16LE(24, 28);

    // Scale the original white H symmetrically about the centre of the icon.
    const unit = size / 64;
    const margin = Math.round(14 * unit);
    for (let y = 0; y < size; y++) {
        for (let x = 0; x < size; x++) {
            const column = Math.min(x, size - x - 1);
            const row = Math.min(y, size - y - 1);
            const letter =
                column >= margin && row >= 12 * unit && (column < 24 * unit || row >= 28 * unit);
            icon.writeUIntLE(letter ? 0xffffff : 0x13437d, 54 + 3 * (y * size + x), 3);
        }
    }
    return icon;
}
