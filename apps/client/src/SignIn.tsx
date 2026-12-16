import { authMessages, type Session } from './adminAuth.js';

export function SignIn({ session }: { session?: Extract<Session, { authenticated: false }> }) {
    const reason = session?.reason;
    return (
        <main className="mx-auto max-w-lg px-5 py-12 sm:py-24">
            <header className="mb-5 flex flex-wrap items-center gap-4">
                <span className="wordmark">HAGEMANN</span>
                <span className="muted">Microsoft 365</span>
            </header>
            <section className="panel overflow-hidden">
                <div className="campaign">
                    <p className="text-sm text-blue-100">Outlook</p>
                    <h1 className="mt-1 text-2xl">Správa podpisů</h1>
                </div>
                <div className="space-y-5 p-6 sm:p-8">
                    {!session ? (
                        <p role="status">Ověřuji přihlášení…</p>
                    ) : (
                        <>
                            {reason && (
                                <p
                                    className={reason === 'logout' ? 'notice' : 'warning'}
                                    role="status"
                                >
                                    {authMessages[reason]}
                                </p>
                            )}
                            <p>
                                Pro přístup k podpisům a kampaním se přihlaste firemním účtem
                                správce.
                            </p>
                            <a className="primary w-full" href="/auth/login">
                                Přihlásit se přes Microsoft 365
                            </a>
                        </>
                    )}
                    <div className="border-t border-slate-200 pt-4">
                        <a className="text-btn" href="/status">
                            Stav služby Outlook
                        </a>
                    </div>
                </div>
            </section>
        </main>
    );
}
