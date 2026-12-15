# Doplněk Outlooku pro pilot HAGEMANN

Pilot je určen pouze pro `ondrej.moravec@hagemann.cz`. Doplněk nemění uložené podpisy v Outlooku ani jejich výchozí nastavení. Nechte původní podpisy zapnuté pro případ výpadku. Před nasazením porovnejte zálohu se skutečnými podpisy pro nové zprávy a odpovědi v každém používaném klientovi. Vyřešte [překryv s pravidlem Exchange](exchange.md).

## Podporované chování a omezení

- Pilot vyžaduje [Mailbox 1.13](https://learn.microsoft.com/en-us/javascript/api/requirement-sets/outlook/outlook-api-requirement-sets) a Exchange Online. Cílem je klasický Outlook pro Windows v Microsoft 365 od verze 2304 (sestavení 16327.20248), nový Outlook pro Windows a Outlook na webu. Klasický Outlook spouští samostatný soubor JavaScriptu. Nový Outlook a web načítají stránku s Office.js.
- [OnNewMessageCompose](https://learn.microsoft.com/en-us/office/dev/add-ins/develop/event-based-activation) zahrnuje novou zprávu, odpověď, odpověď všem a přeposlání. **Pouhé otevření uloženého konceptu událost nespustí.** Zachová ruční úpravy i případné starší PF. Při ukončení kampaně zkontrolujte rozpracované koncepty a už otevřené zprávy. Nové zprávy načítají aktuální podpis. Doplněk obsah při odesílání nepřepisuje.
- [OnMessageFromChanged](https://learn.microsoft.com/en-us/office/dev/add-ins/outlook/onmessagefromchanged-onappointmentfromchanged-events) znovu zjistí adresu v poli Od. Před vložením ji doplněk kontroluje podruhé. Při přechodu na jiný účet Exchange sadu doplňků určuje nově zvolený účet. Pokud na něm pilot neběží, zkontrolujte, co ponechal sám Outlook. U aliasů a delegovaných schránek pilot nepoužívejte podpis jiné osoby.
- [getComposeTypeAsync](https://learn.microsoft.com/en-us/javascript/api/outlook/office.messagecompose) odliší typ zprávy a HTML. Pro přeposlání platí podpis pro odpovědi. V prostém textu zůstává původní chování Outlooku. Doplněk nečte text zprávy ani příjemce. Interní a externí zprávy mají stejná pravidla.
- [setSignatureAsync](https://learn.microsoft.com/en-us/javascript/api/outlook/office.body) nastaví celý podpis včetně případného PF. Každé další volání nahrazuje oblast podpisu. Doplněk nepřipojuje HTML na konec zprávy. API omezuje podpis na 30 000 znaků a Microsoft neuvádí podporu inline CSS ani obrázků SVG. Před schválením ověřte v obou kopiích zprávy také rozložení, vložená loga, odkazy a GIF. Nastavení příjemce může zabránit stažení vzdáleného obrázku nebo jeho animaci.
- Jestliže klient nepodporuje potřebná API, přihlášení selže, server podpis neposkytne nebo služba neodpoví včas, doplněk nepoužije žádný záložní zápis do těla zprávy. Časový limit obsluhy je čtyři sekundy. **Doplněk nemá událost při odesílání a odeslání neblokuje.** Při okamžitém odeslání, výpadku nebo práci offline může PF chybět.

## Příprava Entra ID a HTTPS

1. Připravte firemní adresu HTTPS s důvěryhodným certifikátem. Na stejném hostiteli zpřístupněte cestu `/addin/`, `/.well-known/microsoft-officeaddins-allowed.json` a chráněné `GET /api/v1/signature`. Administraci na veřejné adrese doplňku nevystavujte. Neprotokolujte hlavičku Authorization, parametry URL ani těla odpovědí. Stránku doplňku musí být možné načíst v rámci Outlooku.
2. V tenantu HAGEMANN zaregistrujte aplikaci pro vlastní API. Podle [registrace Office SSO](https://learn.microsoft.com/en-us/office/dev/add-ins/develop/register-sso-add-in-aad-v2) nastavte `api.requestedAccessTokenVersion` na `2`, identifikátor API na `api://<hostitel>/<ID aplikace>` a zveřejněte delegovaný rozsah `access_as_user`. Jméno hostitele včetně případného portu musí odpovídat manifestu. Předem povolte tomuto rozsahu klienty Office uvedené v dokumentaci pro cílové platformy. Identifikátor `ea5a67f6-b6f3-4338-b240-c655ddc3cc8e` zahrnuje všechny klienty Office. Nastavte souhlas správce pro `openid` a `profile`. API nevolá Graph a nepotřebuje oprávnění ke čtení či odesílání pošty ani tajný klíč aplikace.
3. V prostředí sestavení nebo v kořenovém `.env` nastavte `ADDIN_ORIGIN` na adresu HTTPS bez koncového lomítka a `ADDIN_CLIENT_ID` na ID aplikace v Entra. Odpovídající identitu, tenant a pilotní účet nakonfigurujte na serveru podle [README](../README.md). V kořeni projektu spusťte `npm run build`. Výchozí manifest s adresou localhost a zástupným identifikátorem je určen pro lokální kontrolu sestavení.
4. Zkontrolujte, že adresa `/addin/runtime.js` v sestaveném manifestu přesně odpovídá položce v [seznamu pro SSO](https://learn.microsoft.com/en-us/office/dev/add-ins/develop/use-sso-in-event-based-activation). Na `/addin/runtime.html`, `/addin/runtime.js`, `/addin/icon.bmp` a seznamu musí být odpověď 200 bez přihlášení. API smí podpis vydat pouze oprávněnému uživateli.
5. V [centru pro správu Microsoft 365](https://learn.microsoft.com/en-us/office/dev/add-ins/develop/event-based-activation#admin-managed-deployment) zvolte **Nastavení → Integrované aplikace → Nahrát vlastní aplikaci → Doplněk Office s manifestem XML**. Použijte sestavený soubor `apps/server/dist/public/manifest.xml`. Zkontrolujte [oprávnění ReadWriteItem](https://learn.microsoft.com/en-us/office/dev/add-ins/outlook/understanding-outlook-add-in-permissions) a přiřaďte pouze pilotní účet. Při změně hostitele nebo ID aplikace sestavte doplněk znovu a aktualizujte jeho manifest.

Pro kompatibilitu se staršími verzemi klasického Outlooku s Mailbox 1.13 používá MVP tiché `Office.auth.getAccessToken` (legacy Office SSO). Nepoužívá zrušené tokeny Exchange. Před rozšířením porovnejte skutečné verze klientů s [požadavky Nested App Authentication](https://learn.microsoft.com/en-us/javascript/api/requirement-sets/common/nested-app-auth-requirement-sets). Pro nové klienty Microsoft [doporučuje MSAL a NAA](https://learn.microsoft.com/en-us/office/dev/add-ins/outlook/authentication).

## Kontrola pilotu

Při místní kontrole 15. 12. 2026 prošel sestavený vývojový manifest validací proti [schématům Microsoftu MS-OWEMXML, oddíly 5.2 až 5.7](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-owemxml/c6a06390-34b8-4b42-82eb-b28be12494a8). Obě události z manifestu spustily sestavený skript v simulovaném prostředí Office. Testy v `apps/server/test/addin.test.ts` používají napodobeninu Office.js. Neověřují nasazení, přihlášení, vykreslení ani přepravu zprávy.

Následující tabulka uvádí očekávané výsledky. Pro klasický Outlook, nový Outlook a web veďte oddělené záznamy mimo Git. Zapište datum, klienta a sestavení, ID ověřené verze a výsledek každého bodu.

| Zkouška | Očekávaný výsledek |
| --- | --- |
| Nová HTML zpráva během kampaně | Při psaní se zobrazí osobní podpis a jediný GIF 600 × 240 bez dalšího textového odkazu. |
| Odpověď, odpověď všem a přeposlání | Pod nově napsaným textem je odpovídající podpis a PF, pokud je pro tento režim podpis nastaven. Citovaná historie zůstává beze změny. |
| Uložit, zavřít a dvakrát otevřít koncept | Vlastní text i počet PF v podpisu zůstanou stejné. |
| Opakovaně vybrat Od, změnit účet a vrátit se k pilotu | Po návratu je jeden správný podpis a nejvýše jedno PF. Zkontrolujte i mezistav u druhého účtu bez odeslání. |
| Odeslat na schválené interní a externí testovací adresy | Porovnat nově napsanou část v Odeslané poště a v obou doručených kopiích. Počet PF a osobní podpis mají odpovídat náhledu při psaní. |
| Odpojit službu v testovacím prostředí | Odeslání je možné i bez přístupu k podpisu. |
| Po ručním nebo časovém ukončení | Nová zpráva i odpověď mají původní ověřený podpis bez PF. Zkontrolujte doručenou kopii i Odeslanou poštu. |

Při nesrovnalostech odeberte přiřazení doplňku pilotu, ponechte původní nastavení Outlooku a ověřte [stav pravidla Exchange](exchange.md). Nasazení pro další zaměstnance vyžaduje výslovné schválení výsledku pilotu.
