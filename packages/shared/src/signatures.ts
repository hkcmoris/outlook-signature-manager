export const PILOT_EMAIL = 'ondrej.moravec@hagemann.cz';
export const FORMS_EMAIL = 'formulare@hagemann.cz';
export const PF_END = '2027-01-09T23:00:00Z';
export const PF_URL = 'https://hagemann.cz/pf/pf.gif';
export const PF_HTML = `<div data-hagemann-pf="2027"><img src="${PF_URL}" width="600" height="240" alt="PF HAGEMANN 2027"></div>`;

export type Mode = 'new' | 'reply';
export const SOURCES = ['classic', 'web', 'new-outlook', 'manual', 'edit', 'demo'] as const;
export type Source = (typeof SOURCES)[number];

export interface SignatureInput {
    name: string;
    source: Source;
    newHtml: string | null;
    replyHtml: string | null;
}

export interface SignatureVersion extends SignatureInput {
    id: string;
    createdAt: string;
    verifiedAt: string | null;
    digest: string;
    newPreview: string | null;
    replyPreview: string | null;
}

export interface Account {
    // Synced mailboxes can have pending backups but never publish signatures.
    directoryOnly?: boolean;
    backupUnavailable?: boolean;
    activity?: { automaticAt: string | null; manualAt: string | null } | null;
    // Present for the PF-only pilot. Null means counters are unavailable.
    activation?: { automatic: number; manual: number } | null;
    email: string;
    name: string;
    group: string;
    versions: SignatureVersion[];
    verifiedId: string | null;
    baselineId: string | null;
    conflict: boolean;
    status: 'verified' | 'pending' | 'missing';
    eligible: boolean;
}

export interface Dashboard {
    directory?: {
        syncedAt: string | null;
        stale: boolean;
        memberCount: number;
        backupsUnavailable?: boolean;
    };
    accounts: Account[];
    campaign: {
        endsAt: string;
        endedAt: string | null;
        active: boolean;
        exchangeCleared: boolean;
    };
    revision: number;
    mode: 'demo' | 'pilot';
}
