import type { SignatureInput } from '@outlook-signature-manager/shared';
import { Icon } from './ui.js';

interface PendingReviewProps {
    displayed: number;
    offered: number;
    demo: boolean;
    edit: boolean;
    verify: () => void;
}

export function PendingReview({ displayed, offered, demo, edit, verify }: PendingReviewProps) {
    return (
        <div className="notice space-y-2">
            <p>
                <strong>V náhledu je neověřená verze {displayed}.</strong>{' '}
                {demo
                    ? 'V testovacím režimu server nenabízí doplňku žádnou verzi.'
                    : offered
                      ? `Server zatím nabízí doplňku ověřenou verzi ${offered}.`
                      : 'Server zatím doplňku nenabízí žádnou ověřenou verzi.'}
            </p>
            <p>
                Aby se ověřený podpis vložil do další zprávy, odpovědi nebo přeposlání, musí se
                doplněk při psaní úspěšně spustit. Podpis uložený v Outlooku se nemění.
            </p>
            <div className="flex flex-wrap items-center justify-between gap-2">
                <span>
                    {edit
                        ? 'Zkontrolujte obě varianty úpravy.'
                        : 'Porovnejte obě varianty s Outlookem.'}
                </span>
                <button className="primary" type="button" onClick={verify}>
                    <Icon name="check" />
                    Ověřit verzi {displayed}
                </button>
            </div>
        </div>
    );
}

export function ReviewChecks({ version }: { version: SignatureInput }) {
    return (
        <>
            {(['newHtml', 'replyHtml'] as const).map((field) => {
                const mode = field === 'newHtml' ? 'nové zprávy' : 'odpovědi a přeposílání';
                const enabled = !!version[field];
                return (
                    <label className="check-label" key={field}>
                        <input type="checkbox" required />
                        {version.source !== 'edit'
                            ? `Nastavení pro ${mode} odpovídá Outlooku (${enabled ? 's podpisem' : 'bez podpisu'}).`
                            : enabled
                              ? `Náhled podpisu pro ${mode} odpovídá zamýšlené úpravě.`
                              : `Pro ${mode} má být vkládání podpisu doplňkem vypnuté.`}
                    </label>
                );
            })}
        </>
    );
}
