import { useState } from 'react';
import type { SignatureInput } from '@outlook-signature-manager/shared';
import { decodeHtml, selfContained } from './signatureImport.js';
import { sources } from './ui.js';

interface Part {
    html: string;
    images: File[];
}

interface PartFieldProps {
    label: string;
    part: Part;
    change: (part: Part) => void;
}

function PartField({ label, part, change }: PartFieldProps) {
    const [error, setError] = useState('');
    const [reading, setReading] = useState(false);

    async function read(file: File) {
        setReading(true);
        setError('');
        try {
            change({ html: decodeHtml(await file.arrayBuffer()), images: [] });
        } catch {
            setError('Soubor nelze přečíst. Zkuste uložit HTML v kódování UTF-8.');
        } finally {
            setReading(false);
        }
    }

    return (
        <fieldset className="space-y-2" disabled={reading}>
            <label>
                {label}
                <textarea
                    required
                    value={part.html}
                    rows={5}
                    spellCheck={false}
                    placeholder="Vložte podpis z Outlooku nebo zdrojový kód HTML…"
                    onChange={(event) => change({ ...part, html: event.target.value })}
                    onPaste={(event) => {
                        const markup = event.clipboardData.getData('text/html');
                        if (!markup) return;
                        event.preventDefault();
                        const html =
                            markup.match(
                                /<!--StartFragment-->([\s\S]*?)<!--EndFragment-->/i,
                            )?.[1] ?? markup;
                        const input = event.currentTarget;
                        input.setRangeText(html, input.selectionStart, input.selectionEnd, 'end');
                        change({ ...part, html: input.value });
                    }}
                />
            </label>
            <div className="flex flex-wrap gap-3 text-xs">
                <label className="file-btn">
                    Načíst HTML
                    <input
                        type="file"
                        accept=".htm,.html"
                        className="sr-only"
                        onChange={(event) => {
                            const file = event.target.files?.[0];
                            if (file) void read(file);
                            event.target.value = '';
                        }}
                    />
                </label>
                <label className="file-btn">
                    Připojit obrázky {part.images.length > 0 && '(' + part.images.length + ')'}
                    <input
                        type="file"
                        accept="image/png,image/jpeg,image/gif"
                        className="sr-only"
                        multiple
                        onChange={(event) =>
                            change({ ...part, images: Array.from(event.target.files ?? []) })
                        }
                    />
                </label>
            </div>
            {error && <p role="alert">{error}</p>}
        </fieldset>
    );
}

interface SignatureFormProps {
    initial?: SignatureInput;
    email: string;
    onSave: (version: SignatureInput) => Promise<void>;
}

export function SignatureForm({ initial, email, onSave }: SignatureFormProps) {
    const [source, setSource] = useState<SignatureInput['source']>(initial ? 'edit' : 'manual');
    const [name, setName] = useState(initial?.name ?? '');
    const [enabled, setEnabled] = useState(initial?.newHtml !== null);
    const [message, setMessage] = useState<Part>({ html: initial?.newHtml ?? '', images: [] });
    const [reply, setReply] = useState<Part>({ html: initial?.replyHtml ?? '', images: [] });
    const [replyType, setReplyType] = useState(
        !initial
            ? ''
            : !initial.replyHtml
              ? 'off'
              : initial.replyHtml === initial.newHtml
                ? 'same'
                : 'different',
    );
    const [busy, setBusy] = useState(false);
    const [error, setError] = useState('');

    async function save() {
        setBusy(true);
        setError('');
        try {
            const newHtml = enabled ? await selfContained(message.html, message.images) : null;
            const replyHtml =
                replyType === 'same'
                    ? newHtml
                    : replyType === 'off'
                      ? null
                      : await selfContained(reply.html, reply.images);
            await onSave({ name: name.trim(), source, newHtml, replyHtml });
        } catch (reason) {
            setError(reason instanceof Error ? reason.message : 'Podpis se nepodařilo uložit.');
        } finally {
            setBusy(false);
        }
    }

    return (
        <form
            onSubmit={(event) => {
                event.preventDefault();
                void save();
            }}
        >
            <fieldset disabled={busy} className="space-y-5">
                <p className="muted">{email} · Nová verze se uloží ke kontrole bez PF.</p>
                <div className="grid gap-3 sm:grid-cols-2">
                    <label>
                        Název podpisu
                        <input
                            required
                            maxLength={120}
                            value={name}
                            onChange={(event) => setName(event.target.value)}
                        />
                    </label>
                    <label>
                        Zdroj
                        <select
                            value={source}
                            onChange={(event) =>
                                setSource(event.target.value as SignatureInput['source'])
                            }
                        >
                            {Object.entries(sources).map(
                                ([key, text]) =>
                                    key !== 'demo' &&
                                    (key !== 'edit' || initial) && (
                                        <option key={key} value={key}>
                                            {text}
                                        </option>
                                    ),
                            )}
                        </select>
                    </label>
                </div>
                <label className="check-label">
                    <input
                        type="checkbox"
                        checked={enabled}
                        onChange={(event) => {
                            setEnabled(event.target.checked);
                            if (!event.target.checked && replyType === 'same') setReplyType('');
                        }}
                    />
                    Vkládat podpis do nových zpráv
                </label>
                {enabled && (
                    <PartField label="Nová zpráva · HTML" part={message} change={setMessage} />
                )}
                <label>
                    Odpovědi a přeposílání
                    <select
                        required
                        value={replyType}
                        onChange={(event) => setReplyType(event.target.value)}
                    >
                        <option value="" disabled>
                            Vyberte podle nastavení Outlooku
                        </option>
                        {enabled && <option value="same">Stejný podpis jako u nové zprávy</option>}
                        <option value="different">Vlastní podpis</option>
                        <option value="off">Bez podpisu</option>
                    </select>
                </label>
                {replyType === 'different' && (
                    <PartField label="Odpověď a přeposlání · HTML" part={reply} change={setReply} />
                )}
                <p className="muted">
                    U místního exportu připojte také obrázky PNG, JPG nebo GIF ze složky podpisu.
                    Vloží se přímo do HTML. Původní soubory si uschovejte.
                </p>
                {error && <p role="alert">{error}</p>}
                <button className="primary" type="submit">
                    {busy ? 'Ukládám…' : 'Uložit ke kontrole'}
                </button>
            </fieldset>
        </form>
    );
}
