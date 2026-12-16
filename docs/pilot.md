# HAGEMANN · kontrola pilotu 15. 12. 2026

Toto je záznam výchozího stavu. Na něj navazuje [instalace služby a registrace Entra 16. 12.](windows-pilot.md).

**Účet** `ondrej.moravec@hagemann.cz`. V místní administraci je ověřená verze 2 z webového editoru, verze 1 zachycuje místní export. Nasazení doplňku má nula účtů. Doplněk není registrovaný v tenantu ani nasazený v Outlooku. Pravidlo Exchange je při této kontrole stále aktivní.

## Jak byl zjištěn původní podpis

| Klient | Zjištěno na pilotním účtu | Meze ověření |
| --- | --- | --- |
| Klasický Outlook pro Windows | Nainstalováno sestavení 16.0.20625.20206. V `%APPDATA%\Microsoft\Signatures` byl soubor OM pro danou adresu v HTM, RTF a TXT z 14. 11. 2024 a složka `_soubory`. Místní mezipaměť nastavení ukazovala OM pro nové zprávy i odpovědi. U všech 7 souborů kopie odpovídá SHA-256 zdroje. | Samostatné spuštění klasického klienta otevřelo opět nový Outlook. Výchozí volby a skutečné psaní v klasickém klientovi nebylo možné potvrdit v jeho vlastním okně. Místní data mohou být starší. |
| Nový Outlook pro Windows | V Nastavení → Účty → Podpisy byl pro pilotní adresu vybraný OM v obou polích. V editoru OM byly zatržené obě výchozí volby. Vizuálně potvrzeno jméno, funkce, úvod a logo. Vedle OM existuje PF26, není výchozí. | Nekontroloval jsem datové úložiště aplikace. Obsah v editoru jsem neuložil ani neměnil. |
| Outlook na webu | V Nastavení → Účet → Podpisy je výchozí OM pro nové zprávy i pro odpovědi a přeposílání. V seznamu je také PF26. Z otevřeného editoru OM jsem převzal HTML do místního formuláře, včetně vloženého PNG a dvou odkazů. | Jde o obsah dostupný v editoru. HTML může Outlook při načtení upravit. Nejde o export cloudového úložiště. |

Microsoft popisuje [umístění souborů klasického Outlooku](https://support.microsoft.com/en-us/outlook/find-and-transfer-outlook-data-files-from-one-computer-to-another), [roaming od verze 2303 a případné potíže synchronizace](https://support.microsoft.com/en-us/support/known-issues/signatures-are-not-syncing-between-outlook-desktop-and-outlook-web-app) i [volbu podpisů pro různé klienty](https://support.microsoft.com/en-us/outlook/mail/how-to-add-and-change-an-email-signature-in-outlook). Vedle místních podpisů existují podpisy spojené s účtem Microsoft 365. U nového Outlooku a webu se proto řiďte nastavením konkrétního účtu. Shodné názvy ještě nedokládají shodný obsah.

Microsoft [neplánuje správu roamingových podpisů přes Graph](https://learn.microsoft.com/en-us/powershell/module/exchangepowershell/set-organizationconfig#-postponeroamingsignaturesuntillater). Pro úplný výpis těchto podpisů a jejich výchozích přiřazení jsem nenašel podporované veřejné API. U [Get-MailboxMessageConfiguration](https://learn.microsoft.com/en-us/powershell/module/exchangepowershell/get-mailboxmessageconfiguration) Microsoft upozorňuje, že při roamingu nefungují pole SignatureHtml a SignatureText. Parametr SignatureName není doložený způsob úplného exportu. Organizační přepínač roamingu nebyl ověřen přímo v Exchange PowerShellu ani měněn. Místní registr sloužil jen jako podpůrný údaj. Aplikace nepoužívá privátní rozhraní webového Outlooku a nevyžaduje čtení celé schránky.

### Kontrola verzí OM

Mezi místním exportem a webovým editorem se liší HTML. V obou zdrojích souhlasí viditelný text po normalizaci mezer, cíle dvou odkazů a obsah PNG po odstranění mezer v Base64. Obě varianty z webového editoru byly uloženy pod stejným názvem OM. Náhled zachoval text i obrázek. V administraci jsem ověřil **verzi 2** podle aktuálního webového editoru, výchozích voleb v novém Outlooku i na webu a obsahu skutečné nové zprávy a odpovědi na webu. Toto ověření se týká zálohy podpisu. Schválení nasazení doplňku je samostatný krok.

Pro další účty až po schválení pilotu porovnejte výchozí varianty v každém používaném klientovi. Klasický Outlook má volby v Soubor → Možnosti → Pošta → Podpisy. Pokud se klienti liší, uložte samostatné verze se zdrojem a s vlastníkem vyberte tu, kterou bude doplněk používat. V pilotu existuje jedna zvolená verze na účet se dvěma variantami. Neaktivní PF26 jsem do aktuálního podpisu nezařadil.

## Skutečné chování před nasazením doplňku

- Na webu jsem otevřel novou zprávu a odpověď na vlastní zprávu. V obou případech se objevil jeden osobní podpis s odpovídajícím textem, odkazy a načteným logem 247 × 61. Outlook v konceptu používá dočasnou adresu obrázku, binární shoda byla ověřena mezi oběma importy. V nové části nebylo PF.
- Po opětovném otevření konceptu odpovědi byl v nové části jeden podpis bez PF. Citované původní sdělení obsahovalo starší podpis a jedno PF. Oba testovací koncepty zůstaly v poště podle přání uživatele. Samostatné přeposlání v Outlooku jsem nezkoušel.
- Porovnal jsem existující interní zprávu odeslanou sobě v 15:19 podle času, účastníků a předmětu. V Odeslané poště byl podpis s jedním logem bez PF. V doručené kopii bylo navíc právě jedno PF 600 × 240. Žádnou novou zprávu jsem neodeslal.
- V Exchange Admin Center → Mail flow → Rules bylo pravidlo **HAGEMANN PF 2027 - temporary** ve stavu Enabled, režimu Enforce s prioritou 39. V rozbaleném seznamu odesílatelů byla přímo adresa pilotu. Podmínka požaduje interního odesílatele, bez omezení na externí příjemce. Akce připojuje GIF na konec zprávy. Při selhání nepřidá nic. Výjimka hledá výraz pro „PF HAGEMANN 2027“ v předmětu nebo těle. Konec v rozhraní byl 10. 1. 2027 00:00, detail 9. 1. 2027 23:00 a komentář uváděl Europe/Prague. Pravidlo jsem nezměnil.
- Samotný alternativní text obrázku nestačí k vyloučení překryvu. Server proto v pilotu zakazuje přiřazení PF až do potvrzení [výjimky pro odesílatele](exchange.md). Aktuální kontrola není důkaz budoucí konfigurace.

## Co prošlo mimo Outlook

V místní administraci jsem zkontroloval náhled obou variant OM. Pod osobním podpisem je samostatný blok s jedním [GIFem](https://hagemann.cz/pf/pf.gif) 600 × 240 bez dalšího odkazu. Zdroj vrátil HTTP 200, image/gif, GIF89a, 439 648 bajtů a opakované značky snímků. Není součástí osobní zálohy.

`npm run pilot:rehearse` načetl místní ověřenou verzi do samostatné databáze v paměti. Dvakrát volal obsluhu Office.js nad simulovanou položkou pro každou kombinaci. V každém případě porovnal celé výsledné HTML s ověřeným náhledem.

| Simulovaný okamžik v Praze | Nová zpráva | Odpověď | Přeposlání |
| --- | --- | --- | --- |
| 9. 1. 2027 23:59:59,999 | OM + jedno PF | OM + jedno PF | OM + jedno PF |
| 10. 1. 2027 00:00:00,000 | OM | OM | OM |

V oddělené ukázkové databázi proběhlo přiřazení skupině, přeskočení neověřené verze, úprava s konfliktem, obnova jednotlivce i skupiny a ruční konec. Testy dále pokrývají restart, neaktuální zápis, selhání služby, závod při přepnutí odesílatele a zamítnutí chybné identity. Sestavený manifest prošel lokální kontrolou podle [XML schémat Microsoftu](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-owemxml/c6a06390-34b8-4b42-82eb-b28be12494a8).

**Zbývá provozní zkouška** podle [matice doplňku](outlook-addin.md). Potřebuje odpovídající registraci Entra, funkční HTTPS, nasazení pouze pilotnímu účtu, vyřešení překryvu a dohodnuté testovací adresy. V reálném doplňku nejsou ověřeny přihlášení, změna účtu, chování při výpadku, vkládání, animace, interní ani externí doručení, Odeslaná pošta ani návrat po expiraci. Rozšíření na zaměstnance čeká na výslovné schválení výsledku pilotu.
