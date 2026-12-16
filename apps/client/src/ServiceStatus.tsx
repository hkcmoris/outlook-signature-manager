import { Icon } from './ui.js';

// Rendered at build time. Only the manifest check runs in the browser.
export function ServiceStatus() {
    return (
        <main className="mx-auto max-w-2xl px-5 py-12 sm:py-24">
            <header className="mb-5 flex flex-wrap items-center gap-4">
                <span className="wordmark">HAGEMANN</span>
                <span className="muted">Microsoft 365</span>
            </header>
            <section className="panel overflow-hidden">
                <div className="campaign">
                    <p className="text-sm text-blue-100">Stav služby</p>
                    <h1 className="mt-1 text-2xl">Podpisy v Outlooku</h1>
                </div>
                <div className="space-y-5 p-6 sm:p-8">
                    <div className="flex flex-wrap items-center justify-between gap-3">
                        <span id="state" className="status pending" role="status">
                            Ověřuji dostupnost…
                        </span>
                        <button id="refresh" type="button" className="secondary" disabled>
                            <Icon name="refresh" />
                            Zkontrolovat znovu
                        </button>
                    </div>
                    <p className="muted">
                        Kontrola ověřuje dostupnost souboru s nastavením doplňku. Instalaci ve vašem
                        Outlooku ani obsah podpisu zde ověřit nelze.
                    </p>
                    <div className="space-y-3 border-t border-slate-200 pt-5">
                        <h2>Jak podpis zkontrolovat</h2>
                        <p>
                            Otevřete v Outlooku novou zprávu. Pokud vám správce doplněk přiřadil,
                            spustí se při psaní automaticky. Na této stránce nic neinstalujete.
                        </p>
                        <a
                            className="primary"
                            href="https://outlook.office.com/mail/"
                            rel="noreferrer"
                        >
                            <Icon name="mail" />
                            Otevřít Outlook
                        </a>
                    </div>
                </div>
            </section>
        </main>
    );
}
