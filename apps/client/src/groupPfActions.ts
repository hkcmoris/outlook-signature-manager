import {
    PILOT_EMAIL,
    type GroupPfCommand,
    type GroupPfDashboard,
    type GroupPfOperation,
    type GroupPfRow,
} from '@outlook-signature-manager/shared';

export const operations: Record<GroupPfOperation, { label: string; description: string }> = {
    approve: {
        label: 'Povolit přístup',
        description:
            'Povolíte službě dlouhodobý přístup k nastavení vybraných schránek i mezi kampaněmi. Vyžaduje samostatné oprávnění v Microsoft 365 a připojení přes Outlook. Obnovovací token se uloží šifrovaně.',
    },
    verify: {
        label: 'Ověřit zálohy',
        description:
            'Potvrzujete kontrolu všech zobrazených podpisů a obou výchozích voleb. Změna originálu bude vyžadovat novou kontrolu.',
    },
    prepare: {
        label: 'Vytvořit kopie',
        description:
            'Služba uloží do Outlooku samostatnou kopii každého používaného výchozího podpisu s PF. Samotné vytvoření kopie nemění výchozí volby.',
    },
    start: {
        label: 'Nastavit PF jako výchozí',
        description:
            'Po ověření přístupu a výjimky Exchange nastaví služba kopie s PF jako výchozí. Vypnuté volby zachová. PF se použije pro interní i externí příjemce.',
    },
    stop: {
        label: 'Vypnout PF',
        description:
            'Vybrané schránky se do této kampaně automaticky nevrátí. Služba obnoví původní volby a zachová výjimku Exchange do konce pravidla. Kopie v Outlooku zůstanou.',
    },
    disconnect: {
        label: 'Odpojit',
        description:
            'Služba obnoví původní volby a ukončí přístup k vybraným schránkám. Oprávnění v Microsoft 365 se ruší samostatně.',
    },
    'start-group': {
        label: 'Schválit skupinovou kampaň',
        description:
            'Zahrnete i budoucí členy skupiny Podpisy HAGEMANN po schválení přístupu a ověření záloh. Pro každou připravenou schránku služba před přepnutím na PF ověří výjimku Exchange. Samostatné piloty se automaticky nezapnou.',
    },
    'stop-group': {
        label: 'Ukončit skupinovou kampaň',
        description:
            'Zastavíte skupinovou kampaň i další automatické zařazování. Služba začne vracet původní volby. Neaktivní kopie v Outlooku zůstanou. Samostatná kampaň Lucie ani vložení doplňkem se tím nevypnou.',
    },
};

export function rowId(row: GroupPfRow): string {
    // The pilot needs a separate review after its inactive copy has been saved.
    const prepared = row.email === PILOT_EMAIL && row.state === 'prepared';
    return [row.email, row.digest, row.variant, prepared].join('|');
}

// Pin each selection to the exact preview version. Never silently narrow a batch.
export function groupCommand(
    group: GroupPfDashboard,
    operation: GroupPfOperation,
    rows: GroupPfRow[],
    reviewed: ReadonlySet<string>,
): GroupPfCommand | null {
    const { revision, stale, enabled, ended } = group;
    const command: GroupPfCommand = { action: 'group-pf', operation, revision, targets: [] };
    if (operation === 'stop-group') return ended ? null : command;
    if (operation === 'start-group') return enabled || ended || stale ? null : command;
    if (!rows.length || rows.some((row) => row.state === 'pilot' || row.state === 'disconnected'))
        return null;
    const pilot = rows.some((row) => row.email === PILOT_EMAIL);
    if (pilot && rows.length !== 1) return null;
    const eligible = rows.every((row) => {
        if (operation === 'disconnect') return row.approved;
        if (operation === 'stop')
            return !ended && !row.manualStop && (row.verified || row.approved);
        if (
            ended ||
            stale ||
            !row.member ||
            !row.digest ||
            row.manualStop ||
            row.state === 'conflict'
        )
            return false;
        const seen = reviewed.has(rowId(row));
        if (operation === 'verify') return !row.verified && seen;
        if (operation === 'approve') return !row.approved && (row.verified || seen);
        if (!row.verified || !row.approved || row.selected) return false;
        if (operation === 'prepare') return row.state !== 'prepared' && row.state !== 'preparing';
        return !pilot || (row.state === 'prepared' && seen);
    });
    if (!eligible) return null;
    return { ...command, targets: rows.map(({ email, digest }) => ({ email, digest })) };
}
