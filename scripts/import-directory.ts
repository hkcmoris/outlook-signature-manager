import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { archiveName, importBackup } from '../apps/server/src/admin/backups.js';

// Run as a server administrator. Never place HTML in environment variables or command arguments.
try {
    if (process.env.COMPUTERNAME !== 'WIN-ABRA' || process.platform !== 'win32')
        throw new Error('Unexpected host');
    const root = 'C:\\ProgramData';
    const bytes = readFileSync(0);
    if (bytes.length > 512 * 1024) throw new Error('Oversized import');
    const input: unknown = JSON.parse(new TextDecoder('utf-8', { fatal: true }).decode(bytes));
    if (!input || typeof input !== 'object' || Array.isArray(input))
        throw new Error('Expected one signature');
    const id = importBackup(
        join(root, 'HagemannOutlookAdmin', 'app', archiveName),
        join(root, 'HagemannOutlookDirectory'),
        input as Record<string, unknown>,
    );
    process.stdout.write('Pending backup ' + id + '\n');
} catch {
    process.stderr.write(
        'Import failed. Check host, directory identity, source and signature HTML.\n',
    );
    process.exitCode = 1;
}
