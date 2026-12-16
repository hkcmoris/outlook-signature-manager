# Interní pilot HAGEMANN

## Stav 16. 12. 2026

- Pilot je omezen na `ondrej.moravec@hagemann.cz`. V Entra je registrovaná aplikace **HAGEMANN Outlook Signatures - pilot** pouze pro tenant HAGEMANN. Podniková aplikace vyžaduje přiřazení a má jediného uživatele s výchozím přístupem. Jeho objektové ID odpovídá účtu Outlooku. Další kontrolu dělá API podle identity uživatele a skutečné adresy odesílatele.
- Entra přijala `api://outlook.hgmann.local/<client-id>` pro tokeny v2. Office má předběžnou autorizaci jen pro delegovaný rozsah `access_as_user`. Schválený souhlas správce s `openid` a `profile` platí pro organizaci. Registrace nemá tajný klíč ani oprávnění ke čtení či odesílání pošty přes Graph. Podrobnosti uvádí [registrace Office SSO](https://learn.microsoft.com/en-us/office/dev/add-ins/develop/register-sso-add-in-aad-v2).
- V centru správy Microsoft 365 proběhla validace XML i nasazení **Podpisy HAGEMANN** verze 1.0.0.0. Průvodce dokončen, stav aplikace OK, v přiřazení pouze Ondřej Moravec. Oprávnění Office `ReadWriteItem` slouží ke změně aktuální zprávy. Spouštěče jsou nová zpráva včetně odpovědí a změna odesílatele. Žádná událost při odesílání.
- 16. 12. v 10:57 správce ověřil verzi podpisu 3. Obě varianty vybírá i čtečka pilotní služby. Při zkoušce v paměti odpovídala nová zpráva, odpověď i přeposlání před termínem ověřené verzi s jediným PF a od termínu stejné verzi bez PF. Databáze zůstala beze změny. Výchozí podpis OM v Outlooku je samostatný a při nedostupnosti doplňku má dál původní znění.
- V 11:10 se na WIN-ABRA nasadila verze doplňku **1.0.1.0** se stejnou identitou a oprávněními. Microsoft 365 potvrdil aktualizaci. V 11:11 při nové zprávě na webu zůstal nativní podpis. Počty HTML, JS, vydaných podpisů ani potvrzení zápisu nevzrostly. V sekci spravované organizací v Outlooku se doplněk v tu chvíli nezobrazoval. [Microsoft uvádí](https://learn.microsoft.com/en-us/microsoft-365/admin/manage/centralized-deployment-faq) až 24 hodin u první instalace a 72 hodin u změny. Z těchto údajů samotných nelze určit příčinu.
- [Distribuce Office doplňků](https://learn.microsoft.com/en-us/microsoft-365/admin/manage/manage-deployment-of-add-ins) může být opožděná. Při prvním otevření nové zprávy po nasazení na webu bylo vidět jedno logo 247 × 61 a dva odkazy v osobním podpisu bez PF. Ani po obnovení nepřibyl při psaní požadavek na server. Přítomnost nativního podpisu sama nepotvrzuje spuštění doplňku.
- Při kontrole pravidla **HAGEMANN PF 2027 - temporary** bylo pravidlo Enabled, Enforce, s prioritou 39. Ve 42 přímo vybraných odesílatelích byl i pilot. Výjimka pro vzor v předmětu nebo těle zůstává zachována. Na pokyn uživatele čeká výjimka pro adresu na prokázané načtení podpisu. Doplněk má do přepnutí vypnuté PF.

## Infrastruktura

Po připojení [webové administrace](admin.md) slouží `/` pro přihlášení správce přes Entra ID. Veřejný stav služby se přesunul na `/status`. Následující kontrola úvodní stránky popisuje první etapu před nasazením administrace.

Po instalaci úvodní stránky 16. 12. 2026 přesměroval HTTP požadavek na kořen webu stavem 302 na [HTTPS](https://outlook.hgmann.local/). HTTPS vrátilo 200 a obsah se shodoval se sestaveným souborem `status.html`. Tlačítko **Zkontrolovat znovu** ověřilo manifest a odkaz **Otevřít Outlook** otevřel v Edge pilotní schránku. Po změně IIS stále souhlasily kontrolní součty všech pěti souborů doplňku. Administrace i lokální čítače zůstaly přes IIS nedostupné (404).

Při zkoušce kolem 9:46 se před otevřením nové zprávy a po něm nezměnily čítače HTML, JS ani Signature. Nulový počet úspěšných vydání podpisu zatím neumožňuje přepnutí z Exchange. Ruční kontrola souborů se do čítačů HTML a JS započítává, otevření samotné úvodní stránky ověřuje pouze manifest.

`SRVAD1` překládá `outlook.hgmann.local` na `192.168.1.13`. HTTPS na `TERMINAL2016` zajišťuje samostatný web IIS `OutlookSignatureProxy` s vazbou SNI. Na serveru byl ověřen certifikát `CN=outlook.hgmann.local` od `HAGEMANN Internal Web CA` platný do 16. 12. 2027. Na pilotní stanici HTTPS kontroluje ESET. Adresa je dostupná ve firemní síti, případně na VPN s interním DNS a důvěryhodnou CA. Veřejný GIF zůstává na webu HAGEMANN.

Pro doplněk IIS posílá pouze požadavky GET a HEAD pro vyjmenované soubory a API podpisu přes HTTPS na `win-abra.hgmann.local:3187`. Windows Firewall pro tento port povoluje v doménovém profilu zdroj `192.168.1.13` a cíl `192.168.1.112`. HTTP.sys používá stávající certifikát stroje bez exportu klíče. [ARR může ignorovat odlišný název certifikátu](https://learn.microsoft.com/en-us/iis/extensions/configuring-application-request-routing-arr/arr-support-added-for-winhttpoptionsecurityflags). Instalátor samostatně ověří název a řetězec certifikátu při instalaci. Při výměně certifikátu kontrolu zopakujte.

Na WIN-ABRA běží automaticky spouštěná služba `HagemannOutlookPilot` pod LocalService. Malý adaptér pro Windows v `scripts/windows/OutlookPilotService.cs` propojuje správce služeb, úložiště certifikátů a Node.js. Server Node naslouchá na náhodném portu na loopbacku. Administrace je v sestavení služby vypnutá včetně lokálního přístupu. Oddělená služba `HagemannOutlookAdmin` na portu 3189 chrání správu serverovou relací a má vlastní registraci v Entra. Pro databázový adresář má její SID oprávnění ke změně.

Soubory služby leží v `C:\ProgramData\HagemannOutlookPilot`. Přístup mají správci, SYSTEM a pro čtení SID služby. Konfigurace je v `app\pilot.env`, soukromá kopie podpisů v `data\Hagemann\OutlookSignatureManager\pilot.sqlite`. Služba otevírá existující databázi jen pro čtení. Režim `ADDIN_ONLY=true` vyžaduje pilotní režim a všechna tři ID pro Entra. Pro každou novou zprávu se vyhodnotí konec kampaně podle času serveru. Po 10. 1. 2027 00:00 v Praze se PF nevydává ani při vypnuté administraci.

## Sestavení a kontrola

Z kořene projektu se správnými proměnnými `ADDIN_CLIENT_ID`, `ADDIN_TENANT_ID`, `ADDIN_PILOT_OID` a otiskem aktuálního certifikátu WIN-ABRA v proměnné PowerShellu `$backendThumbprint` použijte následující příkazy. Žádný identifikátor uživatele neberte z objektu registrace aplikace.

```powershell
$env:ADDIN_ORIGIN = 'https://outlook.hgmann.local'
npm run check
npm run build
$stage = node scripts/stage-pilot.mjs
node scripts/build-status.mjs
.\scripts\windows\install-backend.ps1 -Stage $stage -Client $env:ADDIN_CLIENT_ID -Tenant $env:ADDIN_TENANT_ID -Pilot $env:ADDIN_PILOT_OID -Thumbprint $backendThumbprint -WhatIf
```

Instalátor je pro **první instalaci**. Při existující službě skončí bez přepisu. Vlastní instalace bez `-WhatIf` přenáší přes Kerberos pouze šest souborů sestavení, adaptér a ověřený snímek pilotní databáze. Pro IIS použijte na TERMINAL2016 ve zvýšeném 64bitovém Windows PowerShellu `scripts\install-outlook-iis.ps1 -IssueCertificate`. Použije stávající odpovídající certifikát nebo vystaví neexportovatelný serverový certifikát jen pro tento název. Pro úvodní stránku zkopírujte `.pilot\dist\status.html` vedle `scripts\windows\install-start-page.ps1` a spusťte druhý skript. Ten zálohuje web.config do ProgramData, přidá přesnou vazbu HTTP a přesměrování na HTTPS pouze pro pilotní název.

Pro správu Microsoft 365 použijte soubor `$stage\service\apps\server\dist\public\manifest.xml`. Nepoužívejte výchozí lokální sestavení. Při první kontrole před nasazením administrace z pracovní stanice souhlasilo SHA-256 všech pěti souborů včetně manifestu, HTML, JS, ikony a seznamu pro Office SSO. Anonymní požadavek na API vrátil 401, administrace i čítače na IIS vrátily 404.

## Diagnostika nasazení pilotu

Na pracovní stanici zkontrolujte `https://aka.ms/olksideload` po přihlášení do správného účtu v Edge. V části **Spravováno správcem** a **Moje doplňky** ověřte dostupnost aplikace **Podpisy HAGEMANN**. Stav OK v centru správy Microsoft 365 je jen potvrzení přiřazení. [Get-App -Mailbox](https://learn.microsoft.com/en-us/powershell/module/exchangepowershell/get-app?view=exchange-ps#-mailbox) nezobrazuje instalace správce z Integrated Apps. Pro zkoušku jediného účtu podporuje Microsoft [osobní instalaci stejného XML](https://learn.microsoft.com/en-us/office/dev/add-ins/outlook/sideload-outlook-add-ins-for-testing). Nepoužívejte nové ID pro stejnou funkci. Před instalací ověřte stávající položky. Po doručení centrálního nasazení znovu zkontrolujte počet aktivací a zda nezůstala další instalace.

V nové zprávě nejprve ověřte automatickou aktivaci bez klikání na příkazy. Od verze 1.0.1.0 lze následně zkusit **Aplikace → Podpis HAGEMANN → Vložit ověřený podpis**. Panel při otevření nezasahuje do zprávy. Tlačítko nahrazuje podpis v aktuální zprávě a vypisuje výsledek nebo fázi chyby. Úspěšné načtení zvyšuje `Signature`, ale ruční vložení neposílá `applied-new` ani `applied-reply`. Ruční úspěch nestačí k přechodu z Exchange.

Pro aktualizaci hostovaného XML z 1.0.0.0 na 1.0.1.0 vyžaduje skript `update-pilot-runtime.ps1` jednorázový přepínač `-UpgradeManifest`. Zvlášť aktualizujte stejný doplněk se stejným přiřazením v Integrated Apps. Na starším IIS pravidlo pro statické soubory zahazuje parametr velikosti ikony. Skript `scripts/windows/update-toolbar-icons.ps1` na TERMINAL2016 zálohuje web.config a doplní pravidlo pouze pro `/addin/icon.bmp?size=16`, `32` a `80`. Ověřte rozměry odpovědí přes HTTPS. Bez pravidla IIS vrací výchozí ikonu 64 × 64.

Pro opakování simulace bez lokálního serveru podporuje `scripts/rehearse-pilot.ts` parametry `--read-only <cesta k pilot.sqlite>`. Čte pouze ověřený účet před kampaní, obě varianty ověřuje přes čtečku služby a simuluje termín v samostatné paměťové databázi. Spouštějte na hostiteli databáze. Pro test nepřenášejte soubor s podpisy na pracovní stanici.

Nový Outlook a web načítají HTML s `Office.onReady()` a následně skript s obsluhou událostí. Klasický Outlook načítá přímo JavaScript. Podrobnosti viz [inicializace Office.js](https://learn.microsoft.com/en-us/office/dev/add-ins/develop/initialize-add-in) a [diagnostika aktivace](https://learn.microsoft.com/en-us/office/dev/add-ins/testing/troubleshoot-event-based-and-spam-reporting-add-ins).

Při vypnutém klientském PF lze po `npm run check` a produkčním sestavení aktualizovat kód pilotu příkazem `.\scripts\windows\update-pilot-runtime.ps1 -Stage $stage -Client $env:ADDIN_CLIENT_ID`. Skript ověří shodu manifestu, ikony a souboru pro Office SSO, uloží předchozí verzi na WIN-ABRA, zastaví službu pilotu jen pro výměnu, zkontroluje spuštění a při selhání se pokusí obnovit předchozí soubory. Nevyměňuje databázi, konfiguraci ani službu správy.

Porovnejte dvě spuštění `.\scripts\windows\check-pilot.ps1` před a po jedné akci v Outlooku. Zaznamenejte začátek relace služby a mezi měřeními neotvírejte ručně soubory doplňku.

| Čítače | Co ověřit |
| --- | --- |
| HTML, JS | Webový klient načetl soubory. Při nulovém rozdílu ověřte instalaci, mezipaměť, HTTPS a přístup k internímu serveru z Outlooku. |
| compose, format, type, sender, changed | Získání typu zprávy, HTML a pole Od. Při změně odesílatele se původní požadavek zahodí. |
| sso, sso-130xx | Přihlášení Office a předběžnou autorizaci klienta v Entra. |
| fetch, response, Denied, Skipped, Failed | Spojení, odpověď služby a platnost ověření. |
| Signature | Server vydal podpis oprávněnému uživateli. Zkontrolujte také potvrzení zápisu. |
| write, write-číslo, timeout | Výsledek `setSignatureAsync` a časový limit. |
| applied-new, applied-reply | Po úspěšném callbacku klient odeslal potvrzení, server ověřil token. Rozlište novou zprávu a odpověď nebo přeposlání. Vždy ověřte také skutečný vzhled zprávy. |
| event-unauthorized | Server zamítl potvrzení zápisu kvůli neplatnému přihlášení. |

Hlášení chyb mohou vznikat i před přihlášením. Jsou pouze orientační. Adaptér čítá povolené kategorie v paměti, neukládá zprávy, adresy ani tokeny. Pokud se potvrzení nedoručí včas, může skutečný zápis proběhnout i bez záznamu. Odeslání e-mailu se na diagnostiku neváže.

## Serverová kontrola bez zapnuté pracovní stanice

Úloha `HagemannOutlookPilot-Checks-202612` na WIN-ABRA má tři jednorázová spuštění 17., 18. a 19. prosince 2026 v 11:15 pražského času. Vytvořil ji skript `scripts/windows/schedule-pilot-checks.ps1`. Zkušební běh 16. prosince skončil kódem 0. Po třetím termínu nejsou naplánovaná další spuštění.

Úloha běží jako LOCAL SERVICE bez přihlášení zaměstnance. Kontroluje shodu SHA-256 manifestu na IIS s verzí 1.0.1.0 a čte místní souhrnné čítače. Výsledky připisuje do `C:\ProgramData\HagemannOutlookChecks202612\kontroly.txt`. Správce je z firemní sítě přečte na `\\WIN-ABRA\c$\ProgramData\HagemannOutlookChecks202612\kontroly.txt`. Skript v samostatném adresáři má tento účet pouze ke čtení a spouštění, zápis má povolený do souboru výsledků.

Úloha se nepřihlašuje do Microsoft 365, neotevírá Outlook, neodesílá upozornění a nemění pravidla. Hodnoty se počítají od posledního spuštění služby a po restartu se vynulují. Pokud uživatel nepíše, chybějící potvrzení neříká, zda se doplněk do té doby doručil. Před přepnutím stále proveďte řízený test v Outlooku.

## Ověření a přepnutí

1. V kořeni projektu spusťte `.\scripts\windows\check-pilot.ps1`. Zaznamenejte čas spuštění služby a hodnotu Signature. Otevřete v Outlooku novou zprávu z pilotního účtu, počkejte na dokončení aktivace a kontrolu zopakujte. Čítače jsou v paměti od startu služby. Počítají jen požadavky z IIS. Neobsahují uživatele, text, URL ani token. Při změně času startu pořiďte nový výchozí stav. Samotné HTML a JS lze načíst ručně. **Teprve nárůst Signature při psaní** znamená úspěch ověřeného API. Denied znamená HTTP 401, Skipped 204, Failed další neočekávaný stav. Pro přechod na klientské PF musí při kontrolované zkoušce přibýt také potvrzení `applied-new` a `applied-reply`. Porovnejte obě varianty v editoru s ověřenou verzí.
2. Teprve poté proveďte [přechod v Exchange](exchange.md). Změňte pouze výjimku odesílatele pro pilotní účet. S aktivací PF vyčkejte, až je vyloučen překryv.
3. Po potvrzeném vyloučení pilotního odesílatele nastavte na WIN-ABRA `PF_EXCHANGE_CLEARED=true` v `HagemannOutlookPilot\app\pilot.env` a `HagemannOutlookAdmin\app\admin.env` pod `C:\ProgramData`. Restartujte obě služby a ve webové správě přiřaďte kampaň jen ověřenému pilotovi. Web upravuje živou databázi. Po převzetí správy webem skript `publish-signature.ps1` blokuje přepsání databáze místní kopií.
4. Porovnejte novou zprávu, odpověď, znovu otevřený koncept, Odeslanou poštu a doručenou kopii. Oddělte PF citované z historie od aktuálního podpisu. K testu odeslání je schválena jedna zpráva a její odpověď pouze na vlastní adresu. Ostatní zaměstnanci a odesílání externím adresátům zůstávají mimo pilot.
5. Pro ruční konec ukončete kampaň ve webové správě a vyřešte případný konflikt. Změnu služba uvidí při dalším požadavku. Nouzově nastavte `PF_EXCHANGE_CLEARED=false` v obou souborech a restartujte nejprve `HagemannOutlookPilot`, pak `HagemannOutlookAdmin`. Po vypnutí ověřte nový koncept. Dříve uložené zprávy služba nemění.
