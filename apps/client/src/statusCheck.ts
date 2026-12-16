const state = document.querySelector<HTMLElement>('#state')!;
const refresh = document.querySelector<HTMLButtonElement>('#refresh')!;
const expectedId = '4e49a598-7c58-4c36-ab62-a3fb92fd45e9';

async function checkStatus(): Promise<void> {
    refresh.disabled = true;
    state.className = 'status pending';
    state.textContent = 'Ověřuji dostupnost…';
    try {
        const response = await fetch('/manifest.xml', {
            credentials: 'omit',
            cache: 'no-store',
            redirect: 'error',
            signal: AbortSignal.timeout(6000),
        });
        if (!response.ok) throw new Error();
        const xml = new DOMParser().parseFromString(await response.text(), 'application/xml');
        const root = xml.documentElement;
        const ids = root.querySelectorAll(':scope > Id');
        if (
            root.localName !== 'OfficeApp' ||
            root.namespaceURI !== 'http://schemas.microsoft.com/office/appforoffice/1.1' ||
            ids.length !== 1 ||
            ids[0].textContent?.trim().toLowerCase() !== expectedId
        )
            throw new Error();
        state.className = 'status verified';
        state.textContent = 'Manifest doplňku je dostupný';
    } catch {
        state.className = 'status conflict';
        state.textContent = 'Dostupnost se nepodařilo ověřit';
    } finally {
        refresh.disabled = false;
    }
}

refresh.addEventListener('click', () => void checkStatus());
void checkStatus();
