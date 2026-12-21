export const PILOT_EMAIL = 'ondrej.moravec@hagemann.cz';
export const LUCIE_EMAIL = 'lucie.kobakova@hagemann.cz';
export const FORMS_EMAIL = 'formulare@hagemann.cz';
export const PF_END = '2027-01-09T23:00:00Z';
export const PF_URL = 'https://hagemann.cz/pf/pf.gif';
export const PF_SK_URL = 'https://hagemann.cz/pf/sk.gif';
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

// Read-only copy of Outlook's settings. This is separate from the published version.
export interface RoamingSignature {
    name: string;
    preview: string;
    text: string;
    formats: ('htm' | 'txt' | 'rtf')[];
}

export interface RoamingSnapshot {
    digest: string;
    createdAt: string;
    newMessage: string;
    replyAndForward: string;
    signatures: RoamingSignature[];
}

export interface RoamingStatus {
    pfCampaign?: {
        state:
            | 'blocked'
            | 'ready'
            | 'queued'
            | 'activating'
            | 'active'
            | 'restoring'
            | 'restored'
            | 'cancelled'
            | 'conflict'
            | 'error'
            | 'ended';
        endsAt: string;
        reason?: string;
        baseline?: string;
        offline: boolean;
        exchangeAfter?: string;
        canRestart?: boolean;
    };
    pfTrial?: {
        state: 'ready' | 'queued' | 'running' | 'active' | 'restored' | 'error' | 'conflict';
        restoreAt?: string;
        reason?: string;
    };
    automatic?: boolean;
    // The hosted group dashboard fetches the selected preview separately.
    detailDigest?: string;
    state: 'waiting' | 'ok' | 'consent' | 'error';
    attemptedAt: string | null;
    syncedAt: string | null;
    snapshot: RoamingSnapshot | null;
}

export interface Account {
    roaming?: RoamingStatus;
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
    groupPf?: GroupPfDashboard;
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

export type GroupPfState =
    | 'waiting'
    | 'pilot'
    | 'review'
    | 'approved'
    | 'connecting'
    | 'preparing'
    | 'prepared'
    | 'exchange'
    | 'activating'
    | 'active'
    | 'restoring'
    | 'restored'
    | 'conflict'
    | 'error'
    | 'disconnected';

export interface GroupPfRow {
    migrated?: boolean;
    email: string;
    name: string;
    digest: string | null;
    variant: 'cz' | 'sk';
    approved: boolean;
    verified: boolean;
    connected: boolean;
    member: boolean;
    selected: boolean;
    manualStop: boolean;
    exchange: 'none' | 'waiting' | 'ready' | 'error' | 'reverting';
    state: GroupPfState;
    reason?: string;
}

export interface GroupPfDashboard {
    revision: number;
    endsAt: string;
    enabled: boolean;
    ended: boolean;
    stale: boolean;
    rows: GroupPfRow[];
}

export interface GroupPfPreview {
    original: RoamingSnapshot;
    planned: RoamingSnapshot | null;
    logoDraft?: { newMessage?: string; replyAndForward?: string };
    reason?: string;
}

export type GroupPfOperation =
    | 'approve'
    | 'verify'
    | 'prepare'
    | 'start'
    | 'stop'
    | 'disconnect'
    | 'start-group'
    | 'stop-group';

export interface GroupPfCommand {
    action: 'group-pf';
    operation: GroupPfOperation;
    revision: number;
    targets: { email: string; digest: string | null }[];
}
