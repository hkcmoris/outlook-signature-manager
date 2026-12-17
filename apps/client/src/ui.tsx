import { useEffect, useRef, type ReactNode } from 'react';
import type { Account, Source } from '@outlook-signature-manager/shared';

export const sources: Record<Source, string> = {
    classic: 'Klasický Outlook',
    'new-outlook': 'Nový Outlook',
    web: 'Outlook na webu',
    manual: 'Ruční import',
    edit: 'Úprava správce',
    demo: 'Testovací podpis',
};

export const statuses = {
    verified: 'Ověřeno',
    pending: 'Ke kontrole',
    missing: 'Chybí',
    unavailable: 'Nedostupná',
};

export function backupState(account: Account): keyof typeof statuses {
    return account.backupUnavailable ? 'unavailable' : account.status;
}

export function prague(timestamp: string): string {
    return new Date(timestamp).toLocaleString('cs-CZ', {
        dateStyle: 'medium',
        timeStyle: 'short',
        timeZone: 'Europe/Prague',
    });
}

const icons = {
    refresh: 'M20 5v6h-6 M4 19v-6h6 M20 11a8 8 0 0 0-15-3 M4 13a8 8 0 0 0 15 3',
    search: 'M16 16l5 5 M18 10.5a7.5 7.5 0 1 1-15 0 7.5 7.5 0 0 1 15 0',
    history: 'M3 4v6h6 M3 10a9 9 0 1 1 2 8 M12 7v5l3 2',
    upload: 'M12 16V3m-5 5 5-5 5 5 M3 15v4a2 2 0 0 0 2 2h14a2 2 0 0 0 2-2v-4',
    pencil: 'M4 16 17 3a1 1 0 0 1 1.4 0l2.6 2.6a1 1 0 0 1 0 1.4L8 20l-5 1z M14.5 5.5l4 4',
    check: 'm5 12 4 4L19 6',
    close: 'M6 6l12 12M6 18 18 6',
    settings:
        'M3 7h3m5 0h10 M3 17h10m5 0h3 M11 7a2.5 2.5 0 1 1-5 0 2.5 2.5 0 1 1 5 0 M18 17a2.5 2.5 0 1 1-5 0 2.5 2.5 0 1 1 5 0',
    calendar: 'M4 5h16v16H4z M8 3v4m8-4v4M4 11h16',
    people: 'M14 8a4 4 0 1 1-8 0 4 4 0 1 1 8 0 M3 20v-1a7 5 0 0 1 14 0v1 M18 5a4 4 0 0 1 0 7 M19 15a5 5 0 0 1 2 5',
    mail: 'M3 5h18v14H3z M3 6l9 7 9-7',
    reply: 'M10 15l-7-6 7-6v4c9 0 11 6 11 13-2-5-5-8-11-8z',
    star: 'M12 2v20 M3.34 7l17.32 10 M3.34 17l17.32-10 M9 3l3 3 3-3 M9 21l3-3 3 3 M2.7 10.1l4.1-1.1-1.1-4.1 M21.3 13.9 17.2 15l1.1 4.1 M2.7 13.9 6.8 15l-1.1 4.1 M21.3 10.1 17.2 9l1.1-4.1',
};

export function Icon({ name }: { name: keyof typeof icons }) {
    return (
        <svg
            aria-hidden="true"
            width="18"
            height="18"
            viewBox="0 0 24 24"
            stroke="currentColor"
            fill="none"
            strokeWidth="1.8"
            strokeLinecap="round"
            strokeLinejoin="round"
        >
            <path d={icons[name]} />
        </svg>
    );
}

export function Status({ account }: { account: Account }) {
    const state = backupState(account);
    return (
        <span className={`status ${account.conflict ? 'conflict' : state}`}>
            {account.conflict ? 'Konflikt' : statuses[state]}
        </span>
    );
}

interface DialogProps {
    title: string;
    onClose: () => void;
    children: ReactNode;
}

export function Dialog({ title, onClose, children }: DialogProps) {
    const ref = useRef<HTMLDialogElement>(null);
    useEffect(() => {
        const dialog = ref.current!;
        dialog.showModal();
        return () => dialog.close();
    }, []);

    return (
        <dialog
            ref={ref}
            aria-labelledby="modal-title"
            onCancel={(event) => {
                event.preventDefault();
                onClose();
            }}
        >
            <header className="flex items-center justify-between gap-3">
                <h2 id="modal-title">{title}</h2>
                <button type="button" className="icon-btn" onClick={onClose} aria-label="Zavřít">
                    <Icon name="close" />
                </button>
            </header>
            {children}
        </dialog>
    );
}
