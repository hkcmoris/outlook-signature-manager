# Webová správa podpisů HAGEMANN

## Přístup

| Adresa | Účel |
| --- | --- |
| [Správa podpisů](https://outlook.hgmann.local/) | Po přihlášení přes Microsoft Entra ID může podpisy spravovat pouze `admin@hagemann.cz`. |
| [Stav služby](https://outlook.hgmann.local/status) | Stránka bez přihlášení kontroluje dostupnost a ID manifestu. Instalaci doplňku a výsledný podpis ověřte v Outlooku. |
| [Místní aplikace](http://127.0.0.1:3000/) | Samostatná aplikace na důvěryhodné stanici správce. Výchozí režim `demo` používá fiktivní účty. Režim `pilot` používá samostatnou místní databázi. |

Pro přístup k interním adresám použijte firemní síť nebo VPN s interním DNS a důvěryhodným certifikátem. Místní aplikace pracuje bez přihlášení přes Entra. Nevystavujte ji přes IIS ani na sdíleném počítači. Postup pro místní spuštění je v [README](../README.md).

1. Na interním webu zvolte **Přihlásit se přes Microsoft 365** a vyberte oprávněný účet správce.
2. Po přihlášení zkontrolujte účet v záhlaví. Při importu porovnejte novou zprávu i odpověď s Outlookem. Při úpravě ověřte, že oba náhledy obsahují zamýšlené změny. Uložení vytvoří verzi čekající na kontrolu. Až do ověření zůstává pro doplněk platná předchozí ověřená verze. Přepínač **Náhled s PF** pouze mění náhled.
3. Po práci zvolte **Odhlásit se**. Tím ukončíte relaci správy podpisů. Přihlášení k ostatním službám Microsoft 365 může zůstat aktivní.

Na dokončení přihlášení máte pět minut. Relace poté platí 30 minut od přihlášení a zaniká i při restartu služby. Při odmítnutí přístupu ověřte výběr účtu a jeho přiřazení v Entra. Po vypršení relace se přihlaste znovu. Pokud se po uložení přeruší spojení, před opakováním zkontrolujte historii verzí.

## Registrace v Microsoft Entra ID

Pro administraci použijte samostatnou aplikaci pro jediný tenant HAGEMANN. U podnikové aplikace vyžadujte přiřazení a přiřaďte pouze oprávněného správce. Registrace doplňku Outlooku a její oprávnění zůstávají oddělené.

- V nastavení ověřování přidejte platformu **Web** s přesnou návratovou adresou `https://outlook.hgmann.local/auth/callback`. Kód zpracovává server. [Microsoft popisuje nastavení návratové adresy](https://learn.microsoft.com/en-us/entra/identity-platform/how-to-add-redirect-uri).
- Přihlášení správce požaduje pouze `openid` a `profile` a používá [autorizační kód s PKCE](https://learn.microsoft.com/en-us/entra/identity-platform/v2-oauth2-auth-code-flow). Synchronizace skupiny používá samostatný aplikační token. Žádná z těchto operací nevyžaduje přístup k poště.
- Do registrace nahrajte veřejnou část [certifikátu aplikace](https://learn.microsoft.com/en-us/entra/identity-platform/certificate-credentials). Soukromý klíč uložte mimo Git a kořen webu. Omezte čtení na účet služby a pověřené správce.
- Server ověřuje podpis a platnost ID tokenu, vydavatele, cílovou aplikaci, nonce, tenant a [objektové ID uživatele](https://learn.microsoft.com/en-us/entra/identity-platform/id-token-claims-reference). Adresa zobrazovaná v záhlaví sama nezakládá oprávnění.

| Proměnná služby | Hodnota |
| --- | --- |
| `ADMIN_TENANT_ID` | ID adresáře HAGEMANN |
| `ADMIN_CLIENT_ID` | ID klienta registrace webové administrace |
| `ADMIN_OID` | ID objektu jediného povoleného **uživatele** z adresáře Entra |
| `ADMIN_CERT_PATH` | Cesta k veřejnému certifikátu X.509 |
| `ADMIN_KEY_PATH` | Cesta k odpovídajícímu soukromému klíči RSA, alespoň 2048 bitů, PKCS#8 PEM |

Konfiguraci předávejte službě při spuštění. V aplikačních protokolech i na proxy vynechte parametry návratové adresy, cookies, tokeny, přihlašovací kódy a obsahy podpisů.

Server ukládá relace do paměti. Prohlížeč dostane jen náhodný identifikátor v cookie s atributy `Secure`, `HttpOnly` a `SameSite=Lax`. Požadavky na administraci a odhlášení vyžadují platnou relaci, kontrolu původu a hlavičku `X-Signature-Admin: 1`. Zahrňte ji i do ověřovacího požadavku na přehled. Přístup k API doplňku má samostatná služba.

## Sestavení a kontrola

Po aktuálním sestavení projektu připraví `node scripts/stage-admin.mjs` samostatnou složku `.pilot/dist/admin-XXXXXX`. Výstup pro Node.js 24 obsahuje `service/apps/server/dist/admin.mjs`, klientský `service/apps/client/dist/index.html` a jeho dva soubory JS a CSS v `assets`. Databáze, certifikát, klíč, provozní konfigurace, stavová stránka a doplněk se tímto skriptem nepřenášejí.

Po nasazení ověřte v anonymním okně přihlašovací stránku a dostupnost `/status`. Bez platné relace nesmí požadavky na `/auth/session` ani na přehled vrátit údaje o účtech. Po přihlášení povoleným účtem zkontrolujte přehled a odhlášení. Po návratu v historii prohlížeče musí přístup znovu vyžadovat platnou relaci.

## Jednorázová instalace na Windows

Postup navazuje na již nainstalovaný [pilot a stavovou stránku](windows-pilot.md). Instalátory zastaví práci, pokud najdou existující instalaci. Při aktualizaci zachovejte databázi, konfiguraci a práva účtů služeb. Před obnovou databáze zastavte obě služby a zálohujte aktuální stav.

1. Z kořene projektu spusťte `Invoke-Command -ComputerName WIN-ABRA -Authentication Kerberos -FilePath .\scripts\windows\prepare-admin.ps1`. Na serveru vznikne `C:\ProgramData\HagemannOutlookAdmin` s omezenými oprávněními a klíčem RSA. Do Entra nahrajte **jen** `keys\client.cer`. Soubor `keys\client.pem` zůstává na serveru.
2. V adresáři HAGEMANN přiřaďte webovou aplikaci jedinému správci. Nastavte proměnné s ID dle tabulky a `$backendThumbprint` s otiskem strojového certifikátu pro HTTPS na WIN-ABRA. Jde o jiný certifikát než pro registraci v Entra.
3. Po kontrolách a produkčním sestavení spusťte nejdřív zkoušku s `-WhatIf`, pak samotnou instalaci.

```powershell
$stage = node scripts/stage-admin.mjs
$params = @{
    Stage = $stage
    Tenant = $env:ADMIN_TENANT_ID
    Client = $env:ADMIN_CLIENT_ID
    Admin = $env:ADMIN_OID
    Thumbprint = $backendThumbprint
}
.\scripts\windows\install-admin-backend.ps1 @params -WhatIf
.\scripts\windows\install-admin-backend.ps1 @params
```

Instalátor ověří zálohu SQLite v souboru `before-admin-*.sqlite` v chráněné složce administrace a zavede službu `HagemannOutlookAdmin`. Jen této službě povolí čtení klíče a změny ve složce pilotní databáze. Služba doplňku má dál pouze čtení. Po úspěchu kontrol povolí Windows Firewall HTTPS na portu 3189 pouze z adresy IIS. Výchozí `PF_EXCHANGE_CLEARED=false` platí pro obě služby. Správa zapisuje rovnou do živé databáze na WIN-ABRA. Kopii z pracovní stanice již nepublikujte.

Na TERMINAL2016 v 64bitovém Windows PowerShellu jako správce spusťte `& '\\WIN-ABRA\C$\ProgramData\HagemannOutlookAdmin\install-admin-iis.ps1'`. Instalační skript před změnou ověří přípojku na WIN-ABRA. Původní `web.config` uloží do `C:\ProgramData\HagemannOutlookIIS\before-admin-*.config`. Při návratu obnovte odpovídající zálohu pouze pro web `OutlookSignatureProxy`, zkontrolujte cesty doplňku a zastavte službu administrace. Změny podpisů ponechte v databázi.

## Ověřeno 16. 12. 2026

- Aplikace **HAGEMANN Outlook Signatures - admin** vyžaduje přiřazení, přidělen je jen správce. Přihlášení proběhlo se souhlasem konkrétního účtu. Volba souhlasu jménem organizace zůstala vypnutá. Server žádá jen `openid profile` a neukládá obnovovací tokeny.
- IIS přes ARR přepisoval doménu externího přesměrování. Adaptér na WIN-ABRA proto předává prohlížeči stránku bez mezipaměti s okamžitým přechodem na ověřenou adresu Microsoftu a záložním odkazem. Společná konfigurace ARR zůstala nedotčená.
- Přihlášení, odhlášení a opětovné přihlášení přes HTTPS prošla. Web zobrazil jednoho pilota, dvě verze a ověřenou verzi 2. V náhledu nové zprávy i odpovědi se načetl GIF 600 × 240. Kontrola proběhla v administraci. Vložení v editoru Outlooku a odeslání se tím neověřují.
- Bez přihlášení vracely `/auth/session` a `/api/v1/dashboard` stav 401. Kontrolní součty pěti souborů doplňku odpovídaly původnímu nasazení.
- Přihlašovací certifikát platí do 16. 12. 2027. Před expirací vytvořte na serveru nový pár klíčů v oddělené chráněné složce, přidejte nový veřejný certifikát do stejné registrace, nastavte cesty v `app\admin.env`, ověřte práva SID služby a restartujte správu. Starý certifikát vyřaďte teprve po ověření nového přihlášení.

## Synchronizace skupiny a aktivace

V hostované správě se skupina **Podpisy HAGEMANN** načte při spuštění služby a každých 15 minut, i když je správce odhlášený. [Microsoft Graph](https://learn.microsoft.com/en-us/graph/api/group-list-members?view=graph-rest-1.0) vrací přímé členy. Přehled přebírá jen uživatele a připojuje oba přímo přiřazené piloty podle ID bez duplicit. Změny v Microsoft 365 se mohou projevit se zpožděním. Odebraný běžný člen po úspěšné aktualizaci zmizí. Při další změně přímých přiřazení v Microsoft 365 je nutné upravit i dvojici pevných účtů v aplikaci.

| Zobrazený stav | Co dokládá |
| --- | --- |
| Automaticky | Doplněk se při psaní nebo změně odesílatele ohlásil s platným tokenem Office pro tuto adresu. |
| Jen ručně | Máme ověřené hlášení po ručním vyvolání, zatím žádné automatické. |
| Čeká na potvrzení | Dosud chybí ověřený kontakt. Instalaci, nečinnost, starou verzi v mezipaměti, chybějící spojení a nedostupné SSO z toho nelze rozlišit. |
| Nedostupné | Stav nelze spolehlivě zjistit. Zkontrolujte poslední synchronizaci a úložiště aktivity. |

Viditelná karta obnovuje stav jednou za minutu mimo rozpracované úpravy. Pro test otevřete z vlastní schránky ve firemní síti nebo přes VPN nový e-mail v Outlooku. Zprávu není nutné odeslat. Samotné otevření panelu či dřívějšího konceptu ani odeslání přes SMTP nespouští tuto kontrolu. U nových členů na doménách hagemann.cz a hagemann.sk musí souhlasit adresa v poli Od s profilem Office a na serveru identifikátor uživatele z ověřeného tokenu se záznamem dané adresy. Ohlášení `mode=activity` nevrací podpis. Hlášení nedokládá zobrazení PF. Distribuce ani synchronizace nezískávají osobní podpisy.

### Záloha zaměstnance mimo aktivní piloty

Zelený údaj **Automaticky** potvrzuje spojení doplňku. [Cloudové podpisy v Outlooku](#cloudové-podpisy-v-outlooku) mají vlastní stav. **Verze pro doplněk** vyžaduje samostatnou kontrolu a schválení. Doplněk nečte tělo zprávy.

Pro schválenou schránku otevřete v nastavení Outlooku **Účet → Podpisy**. Zkontrolujte zvlášť výchozí podpis pro nové zprávy a pro odpovědi a přeposílání. Přeneste pouze HTML zvolených podpisů z jejich editoru, včetně obrázků a odkazů. Nekopírujte rozepsanou zprávu ani citovanou poštu. Zjistěte objektové ID uživatele v Entra a ověřte, že odpovídá účtu. Chybějící údaje nedomýšlejte.

Po `npm run build` připraví `node scripts/stage-admin.mjs` také samostatný importní nástroj `import-directory.cjs` mimo webové soubory. Spouští ho správce pouze na WIN-ABRA. Na standardní vstup přijímá jeden objekt JSON v UTF-8 do 512 KiB. Jde o pole `email`, `oid`, `name` (název podpisu), `source` (například `web`), `newHtml` a `replyHtml`. Pokud je tatáž varianta výchozí v obou případech, zopakujte HTML v obou polích. Vypnutá varianta má hodnotu `null`. Uchovávejte vstup i obrázky mimo Git v chráněném úložišti. Do příkazové řádky zadejte jen cesty k souborům.

Nástroj kontroluje aktuální dvojici adresy a ID proti synchronizaci v `C:\ProgramData\HagemannOutlookDirectory`. Zápis jde do samostatné databáze `C:\ProgramData\HagemannOutlookAdmin\app\signature-backups.sqlite`. Tu při aktualizaci služby zachovejte spolu s `admin.env`. Při prvním importu databáze vznikne v adresáři, který může číst pouze služba administrace, správci a systém. Při chybějící databázi, chybě integrity nebo staré synchronizaci se zálohy nezobrazí a přehled upozorní na nedostupnost.

Shodný poslední import nevytvoří další verzi. Změny vytvoří novou neměnnou verzi ve stavu ke kontrole. Správce vidí historii a bezpečný náhled obou variant. Tato cesta nepovoluje publikaci, přiřazení PF ani změnu výchozího podpisu. Ani adresu znovu přiřazenou jinému objektu nelze použít k načtení zálohy původního vlastníka.

### Doplněk je vidět, ale schránka čeká na potvrzení

1. V nové zprávě z vlastní schránky otevřete **Podpis HAGEMANN**. U běžných členů skupiny tlačítko **Ověřit připojení** pouze ověří přihlášení a odešle ruční hlášení. Při psaní zůstává přihlášení tiché. Samotné otevření panelu nevyvolá výzvu.
2. Po kliknutí má uživatel na potvrzení až 90 sekund. Pokud Microsoft nabídne jednotné přihlášení, ověřte, že zobrazený účet patří uživateli schránky. Při nesouladu výzvu zrušte. [Volby Office pro přihlášení](https://learn.microsoft.com/en-us/javascript/api/office/office.authoptions?view=common-js) umožňují zobrazit přihlašovací dialog a souhlas s profilem. Nevyžadují přístup k poště přes Graph. Ověření nikdy nevloží podpis, ani při přepnutí odesílatele.
3. Výsledek přihlášení v panelu sám o sobě nedokládá zápis aktivity. Ověřte v administraci čas ručního hlášení a potom otevřete další novou zprávu bez klikání. Sledujte čas automatického hlášení. Nic neodesílejte.
4. Při chybě [sso-13006](https://learn.microsoft.com/en-us/office/dev/add-ins/develop/troubleshoot-sso-in-office-add-ins#13006) porovnejte v Entra čas a účet v interaktivních i neinteraktivních protokolech přihlašování. U webového Outlooku může být aplikací **Outlook Online Add-in App** a prostředkem **HAGEMANN Outlook Signatures - pilot**. Ve správě zobrazení přidejte sloupec **Kód chyby přihlášení**. [AADSTS9002341](https://learn.microsoft.com/en-us/entra/identity-platform/reference-error-codes) znamená, že uživatel musí povolit jednotné přihlášení. Samotný kód Office tuto příčinu neurčuje. Pokud výzva chybí, uložte koncept a obnovte přihlášení do webového Outlooku v samostatném běžném profilu pro daný účet.

### Nastavení na WIN-ABRA

1. Aplikace **HAGEMANN Outlook Signatures - admin** používá stávající certifikát pro [přihlášení služby](https://learn.microsoft.com/en-us/entra/identity-platform/v2-oauth2-client-creds-grant-flow). Správce odsouhlasil aplikační role `GroupMember.ReadBasic.All` a `User.ReadBasic.All`. Oprávnění platí pro celý tenant. V kódu je povolen jediný identifikátor skupiny a jen pole id, displayName a mail. Bez druhého oprávnění Graph vrátil neúplné údaje. Přístup do správy zůstává omezený na jediného správce.
2. U aplikace **HAGEMANN Outlook Signatures - pilot** je vypnuto povinné přiřazení pro přihlášení v rámci daného tenantu. Toto nastavení se nevztahuje na aplikaci administrace. Ověřená identita běžného člena nemůže číst cizí podpis ani zapisovat do správy.
3. V `admin.env` i `pilot.env` na serveru nastavte `SIGNATURE_DIRECTORY=C:\ProgramData\HagemannOutlookDirectory`. Pro správu nastavte také `ADMIN_DIRECTORY_SYNC=true`, `ADMIN_FORMS_PILOT=true` a stejná dvě ID `ADDIN_PILOT_OID` a `ADDIN_PROBE_OID` jako ve službě doplňku. Při povolení synchronizace zachovejte nastavení kampaně. Pro web i pro doplněk nasaďte balíčky ze stejného sestavení. Manifest zůstává 1.0.1.0.
4. Vytvořte samostatnou složku pro adresář i její podsložku `activity` s vypnutou dědičností oprávnění z nadřazené složky. SYSTEM a místní správci mají úplný přístup. K adresáři a souboru `roster.json` má `NT SERVICE\HagemannOutlookAdmin` právo změny, `NT SERVICE\HagemannOutlookPilot` čtení. V podsložce `activity` jsou tato práva opačně. Práva dědí i nově vytvořené soubory v příslušné složce. Databáze podpisů je oddělená.
5. Zkontrolujte stav služeb, čas synchronizace, počty účtů a test v Outlooku. Seznam se nahrazuje atomicky až po ověření všech stránek. Při chybě zůstane poslední úplný seznam, po 90 minutách uvidíte varování. Po 24 hodinách bez synchronizace se nové záznamy nepřijímají. Při nečitelném souboru se příjem pozastaví ihned. Poslední známé kontakty v `activity/activity.sqlite` přežijí restart. Klíčem je dvojice ID a adresa, ukládá se poslední automatický a ruční čas UTC. Odebrání člena nemaže jeho starý záznam. Evidence neobsahuje těla zpráv, příjemce, tokeny ani podpisy.

## Cloudové podpisy v Outlooku

Přehled ukazuje počty načtených a čekajících schránek, případné chyby a chybějící souhlasy. Otevřená administrace bez rozpracované úpravy se aktualizuje jednou za minutu. V detailu účtu najdete poslední pokus, čas posledního úspěchu, výchozí podpis pro nové zprávy a pro odpovědi a přeposílání, náhled každého podpisu a jeho prostý text. **Načteno** může znamenat i úspěšně přečtený prázdný seznam. Volba **Bez podpisu** znamená výslovně vypnutou výchozí volbu.

1. Přímý člen skupiny otevře na firemní síti nebo přes VPN v přihlášeném Outlooku novou zprávu, odpověď či přeposlání z vlastní adresy. Odeslání není nutné. Import může spustit i automatické hlášení po změně odesílatele na vlastní adresu. Ověřený identifikátor Office musí odpovídat adrese ve skupině. Ruční kontrola připojení, otevření administrace ani starší hlášení doplňku import nespustí.
2. Služba doplňku použije [delegovanou výměnu OBO](https://learn.microsoft.com/en-us/entra/identity-platform/v2-oauth2-on-behalf-of-flow) pro `https://outlook.office.com/MailboxSettings.Read`. Využívá organizační souhlas. Office může zvlášť požadovat potvrzení jednotného přihlášení. Při běžném čtení se tokeny neukládají. Požadavky GET čtou seznam, obě výchozí volby a dostupné formáty. Jde o experimentální integraci bez záruky stability rozhraní OWS. Nespoléhejte na ni jako na jedinou zálohu.
3. Služba přijímá nejvýše deset podpisů s názvy do 120 znaků a celkovou odpovědí pod 4 MiB. Pro každý podpis vyžaduje HTML a prostý text. Chybějící výchozí volba nebo odkaz na neznámý podpis znamená neúplné čtení. Při chybě zůstane poslední úplná kopie označená jako možná zastaralá. Chyba neblokuje psaní ani odeslání. Další automatické spuštění může čtení opakovat po minutě od chyby nebo po 15 minutách od úspěchu. Omezení se při restartu služby vynuluje. Na pozadí bez spuštění Outlooku se schránka nečte.

### Výchozí podpis Lucie do konce kampaně PF 2027

V detailu Lucie v části **Cloudové podpisy v Outlooku** zkontrolujte náhled uložené kopie **MTZ podpis PF 2027**. Zvolte **Nastavit PF jako výchozí** a potvrďte. Kampaň přepne pouze výchozí volbu pro nové zprávy a volbu pro odpovědi a přeposlání. Obsah ani seznam podpisů neupraví. Do přepnutí lze požadavek zrušit. Samostatnou akci **Obnovit MTZ podpis nyní** použijte pro předčasný návrat jen u Lucie. Globální ukončení kampaně se týká i dalších přiřazení.

1. Obě služby na WIN-ABRA vyžadují skupinový režim, shodné `ROAMING_LUCIE_OID`, `ROAMING_LUCIE_CAMPAIGN=true` a `ROAMING_LUCIE_EXCHANGE_AFTER` v UTC s koncovým Z. Čas nastavte až po ověření výjimky Exchange, nejméně 30 minut po změně. Do té doby se požadavek pouze zařadí. Bez nastaveného času je aktivace blokovaná. Od účinnosti výjimky do přepnutí, po předčasné obnově a na klientech bez tohoto podpisu může pošta odcházet bez PF. Tříminutový test je v tomto režimu vypnutý.
2. Pilotní aplikaci udělte pouze za Lucii delegované oprávnění Exchange Online `MailboxSettings.ReadWrite` (typ `Principal`). Umožňuje měnit i jiná nastavení. Běžná synchronizace nadále žádá pouze čtení. U ověřené Lucie do konce lhůty přijímá i kombinovanou odpověď s přiděleným zápisem. Správcovská API oprávnění pro změnu souhlasů do služby nepatří.
3. První automatické spuštění doplňku z Luciiny schránky ve firemní síti nebo přes VPN po povoleném čase dodá ověřenou identitu Office. Právě otevřený koncept už může mít původní podpis. Po přepnutí zkontrolujte obě volby a novou zprávu v obnoveném Outlooku. Zápis se nespustí bez shody živých dat s otiskem schválené kopie, původní třídílnou zálohou a ověřeným obsahem PF.
4. Před zápisem služba vyžádá také [offline_access](https://learn.microsoft.com/en-us/entra/identity-platform/scopes-oidc#the-offline_access-scope) a ověří skutečnou obnovu přístupu. Při neúspěchu obě volby zůstanou původní. Příkaz v adresáři skupiny obsahuje ID úlohy, ID účtu, otisk zálohy a příznak ukončení. Služba doplňku ukládá stav do `lucie-pf-2027.json` v chráněném adresáři archivu. Jen pro návrat ukládá šifrovaný obnovovací token (AES-256-GCM a RSA-OAEP se SHA-256, vazba na aplikaci, účet a úlohu). Klíč pilotní služby musí zůstat dostupný do obnovy. Prohlížeč dostává pouze stav, termín a otisk.
5. Služba kontroluje požadavky při startu a každých 15 sekund. Obnovu zahájí při ukončení nebo **10. 1. 2027 v 00:00 Praha** (`2027-01-09T23:00:00Z`) i se zavřeným Outlookem. Změnu potvrdí novým čtením. Doba zápisu a synchronizace klientů závisí na Microsoftu. Při výpadku služba pokus opakuje, po restartu zkontroluje nedokončené zápisy. Při zneplatnění přístupu znovu spusťte doplněk z Luciiny schránky. Musí platit přímé členství i osobní souhlas. Při souběžné změně zobrazí konflikt a další přepis zastaví. Ověřte obě volby v Outlooku a podle potřeby ručně vraťte **MTZ podpis**.
6. Obnovovací token se odstraní při dokončení nebo konfliktu. Nejpozději 11. 1. 2027 v 00:00 Praha služba další použití odmítne a při nejbližší kontrole token odstraní. Při odstávce se úklid provede po spuštění. Po ověření návratu [odeberte osobní souhlas](https://learn.microsoft.com/en-us/graph/api/oauth2permissiongrant-delete?view=graph-rest-1.0) a zkontrolujte zachování organizačního čtení. Po dobu běžící kampaně nevypínejte úlohu ani skupinovou synchronizaci.

### Jednorázová zkouška zápisu PF u Lucie

Test je oddělený od přiřazení PF v doplňku. Vyžaduje ověřenou zálohu **MTZ podpis** pro obě výchozí volby a přímé členství Lucie ve skupině. V době zkoušky ze schránky nic neodesílejte. Pravidlo Exchange by mohlo PF přidat znovu.

1. Na obou službách nastavte shodné `ROAMING_PF_TRIAL_UNTIL` v UTC nejvýše hodinu dopředu a ověřte `ROAMING_LUCIE_OID`. Bez těchto nastavení se test nespustí. Pro schválenou zkoušku použijte dočasný delegovaný souhlas pilotní aplikace pro Exchange Online `MailboxSettings.ReadWrite` jen pro Lucii (Principal). Zahrnuje i další nastavení schránky.
2. V administraci rozbalte **Vyzkoušet MTZ podpis PF 2027 v Outlooku**. Po kontrole náhledu lze odeslat jednorázový požadavek s otiskem aktuální zálohy přes zabezpečený POST `/api/v1/campaign/assign`, akce `test-roaming-pf`. Server nepřijímá vlastní HTML, další adresy ani skupinu. Soubor `pf-request-*.json` u seznamu členů a výsledek `pf-result-*.json` u archivu neobsahují přihlašovací údaje.
3. Do deseti minut vytvořte prázdnou zprávu bez příjemců. Při automatickém spuštění doplňku služba ověří identitu a porovná živé podpisy s archivem. Vytvoří samostatnou kopii **MTZ podpis PF 2027**. Při pokračování po přerušené zkoušce musí odpovídat dřívější trojice originálů i obsah nové kopie. Kontrola kopie připouští změny obalu HTML, formátování CSS a interních atributů Outlooku.
4. Po aktivaci obnovte kartu Outlooku a otevřete další zprávu bez příjemců. První zpráva vznikla před dokončením zápisu. Ověřte GIF a obě volby. Test po třech minutách vrátí obě volby a kopii ponechá. Při souběžné úpravě zobrazí konflikt. Během zkoušky službu nerestartujte. Pro obnovu se používá pouze krátkodobý přístup v paměti. Při přerušení nebo chybě zkontrolujte volby v Outlooku a případný konflikt vyřešte ručně.
5. Ověřte návrat obou voleb i shodu originálů, odeberte pouze vytvořený dočasný souhlas a zkontrolujte běžné čtení. Rozšířený rozsah může dočasně způsobit odmítnutí tokenu čtecí službou. [Odebrání souhlasu](https://learn.microsoft.com/en-us/graph/api/oauth2permissiongrant-delete?view=graph-rest-1.0) nezneplatní už vydaný přístupový token před koncem jeho platnosti.

Zápis přes Outlook Cloud Settings je experimentální. Protokol vychází z [veřejné ukázky](https://gist.github.com/lart2150/8b4707a933bb70377f1594e4c658df39). Před změnou se data znovu čtou, souběžnou úpravu mezi čtením a zápisem nelze atomicky vyloučit. Tříminutový test neposkytuje dlouhodobý plánovač návratu roamingových voleb po kampani.

### Nastavení skupinového importu

V obou službách na WIN-ABRA platí `ROAMING_GROUP_ENABLED=true`. Dřívější režim OM a PF26 a časové omezení jednorázové zkoušky se při tom nepoužijí. Nejdříve aktualizujte správu a ověřte, že nová synchronizace označila každou položku souboru `roster.json` příznakem `inGroup`. Poté spusťte aktualizovanou službu doplňku. Při vypnutí příznaku se obnoví předchozí režim pilotů. Úplné vypnutí čtení vyžaduje odebrat `ROAMING_DIRECTORY` v obou službách a restartovat je.

Seznam přímých uživatelů se obnovuje po 15 minutách. Přidané účty mimo skupinu mají `inGroup=false`. Po odebrání člena a synchronizaci se další import a zobrazení jeho kopie zastaví, archiv zůstává zachovaný. Nečitelný, neoznačený nebo alespoň 90 minut starý seznam import a detail zablokuje. Správa načítá při pravidelné obnově pouze stav a otisk poslední kopie. Obsah vyžádá až po výběru schránky přes stávající chráněný GET `/api/v1/dashboard` s hlavičkou `X-Signature-Admin: 1;roaming=<SHA-256>`. Přístup vyžaduje relaci správce, platné členství, aktuální otisk a shodu účtu s ID.

Změna obsahu či výchozí volby založí samostatnou neměnnou kopii v `roaming.sqlite`. SHA-256 zahrnuje ID účtu, adresu, obě volby, HTML včetně odkazů a obrázků, text a případné RTF. Náhledy odstraňují aktivní obsah a cíle odkazů. Zobrazují vložené PNG, JPEG a GIF. Pokud uložený podpis obsahuje obrázek s přesnou adresou `https://hagemann.cz/pf/pf.gif`, načte se po rozbalení náhledu aktuální firemní GIF bez odeslání adresy stránky. Ostatní externí obrázky zůstávají blokované. RTF zůstává na serveru. Tato kopie nemění ověření, verze používané pro odesílání, kampaň, pravidla Exchange ani nastavení Outlooku.

### Nastavení pilotního importu

- Na WIN-ABRA při prvním zřízení spusťte `scripts/windows/prepare-roaming.ps1`. Zřídí oddělené úložiště pod `C:\ProgramData\HagemannOutlookRoaming` a 90denní certifikát. Do registrace **HAGEMANN Outlook Signatures - pilot** patří jen veřejný `keys\client.cer`. Soukromý klíč zůstává na serveru. Ze dvou služeb ho čte pouze `HagemannOutlookPilot`. Přístup mají také místní správci a SYSTEM. Soubory samy nejsou šifrované, používejte chráněný disk a řízenou zálohu mimo Git.
- Obě služby musí mít stejné pilotní ID a `ROAMING_DIRECTORY=C:\ProgramData\HagemannOutlookRoaming\data`. V této složce má služba doplňku právo změn a služba správy pouze čtení. Pouze do `pilot.env` patří `ROAMING_CERT_PATH=C:\ProgramData\HagemannOutlookRoaming\keys\client.cer` a `ROAMING_KEY_PATH=C:\ProgramData\HagemannOutlookRoaming\keys\client.pem`. Sestavte obě služby a web ze stejné verze. Manifest ani IIS se nemění.
- Před vypršením certifikátu zaregistrujte nový veřejný klíč, přepněte cesty doplňku na odpovídající pár, restartujte jeho službu a ověřte nový čas úspěšného načtení. Teprve poté vyřaďte starý certifikát. Pro vypnutí importu odeberte položky `ROAMING_*` a restartujte obě služby. Zachovejte archiv.

### Jednorázová zkouška bez osobního souhlasu

Od 17. 12. 2026 má **HAGEMANN Outlook Signatures - pilot** u Microsoft Graphu organizační souhlas pro delegované `openid profile MailboxSettings.Read`. Změnil se přímo [existující souhlas](https://learn.microsoft.com/en-us/graph/api/oauth2permissiongrant-update?view=graph-rest-1.0) typu `AllPrincipals`. Při kontrole použijte oprávnění podnikové aplikace. Statický seznam požadovaných oprávnění v registraci se nezměnil. Před novým potvrzením souhlasu v portálu zkontrolujte, že dříve udělené rozsahy zůstanou zachované.

Zkouška se vztahuje pouze na `lucie.kobakova@hagemann.cz`. Obě služby musí mít shodné `ROAMING_LUCIE_OID` a `ROAMING_LUCIE_UNTIL` (čas UTC zakončený `Z`). Výchozí prázdné hodnoty ji vypínají. V ostrém testu je pro spuštění vyhrazeno 24 hodin od nasazení.

Při automatickém hlášení z této schránky doplněk nadále dostane prázdnou odpověď HTTP 204. Server nezávisle zkontroluje identitu Office, ID objektu a adresu v seznamu členů mladším než 90 minut. Před výměnou tokenu zaznamená pokus do oddělené databáze. Pro tuto dvojici ID a adresy dovolí jediný pokus i po restartu. Změna pole Od pod jinou identitou ani tlačítko **Ověřit připojení** zkoušku nespustí.

Pokud se čas automatického připojení nezměnil, zkontrolujte v Entra přihlášení k prostředku doplňku ve stejném čase. [AADSTS9002341](https://learn.microsoft.com/en-us/entra/identity-platform/reference-error-codes) znamená, že je potřeba potvrdit jednotné přihlášení. Dokud doplněk nezíská identitu Office, neproběhne ani pokus o čtení nastavení. Po ověření připojení otevřete novou zprávu. V [delegované výměně tokenu](https://learn.microsoft.com/en-us/entra/identity-platform/v2-oauth2-on-behalf-of-flow) už server nemůže zobrazit výzvu k udělení dalšího souhlasu.

Pokud Entra odmítne vydat delegovaný token kvůli chybějícímu souhlasu, administrace zobrazí **Chybí souhlas**. Služba v takovém případě nečte ani seznam podpisů. Samostatnou chybu přihlášení či výzvu k vícefaktorovému ověření nelze považovat za důkaz chybějícího souhlasu. Uživatel nedostane novou žádost o oprávnění. Stav spojení doplňku je nezávislý na výsledku zkoušky.

Při úspěchu se přijme nejvýše deset bezpečně pojmenovaných podpisů z indexu schránky, celkem pod 4 MiB. Výslovně prázdný výchozí podpis se ukáže jako **Bez podpisu**. Neúplná odpověď se nearchivuje. Výsledek se zobrazuje jen při shodě s aktuálním členstvím. Uplynutím lhůty zanikne možnost zahájit čtení, dokončený výsledek zůstane dostupný. Zkouška nezapíná průběžnou synchronizaci, úpravu podpisu ani PF.

Po udělení souhlasu správce proběhlo jedno řízené opakování. Při zastavené službě doplňku skript `scripts/rearm-lucie-trial.mjs` přesunul v jedné transakci původní zamítnutí `AADSTS65001` do neměnné tabulky `lucie_trial_history`. Vyžaduje přesnou adresu, ID účtu a čas původního pokusu v UTC. Pokud už historie nebo záloha existuje, skript nic nezmění. Spuštění služby uvolnilo blokaci v paměti. [Výsledek opakování](windows-pilot.md#ověření-organizačního-souhlasu) je uložený a další pokus se neplánuje.

Při chybě čtení uloží služba do chráněného záznamu `status.reason` pouze kód. Předpona `outlook-` rozlišuje požadavek (`request`), přístup (`access`), omezení četnosti (`throttled`), jiný stav HTTP (`http`), nečitelnou odpověď (`response`), jiný typ než pole (`response-shape`), více než tři záznamy (`record-count`), strukturu nastavení (`index`), chybějící nastavení (`missing-settings`), názvy (`names`), výchozí volby (`defaults`), strukturu podpisu (`signature`) a chybějící formáty (`missing-formats`).

Velikost se kontroluje při čtení hlaviček i rozbaleného obsahu. Kódy `index-size`, `default-size`, `unused-size` a `total-size` rozlišují limity indexu (16 KiB), výchozího podpisu (2 MiB), jiného podpisu v původním pilotu (2 MiB) a celé schránky (pod 4 MiB). Při skupinovém importu může podpis, který se nepoužívá pro žádnou výchozí volbu, využít zbytek celkového limitu. Do zálohy se vždy ukládají všechny podpisy. Starší obecný záznam lze zpřesnit až při dalším čtení. Chybná odpověď ani přihlašovací údaje se do diagnostiky neukládají. Neúplné čtení se nepoužije k aktivaci PF.

## Hranice pilotu

Přístup správce k webu nemění přiřazení doplňku v Microsoft 365 ani pravidlo **HAGEMANN PF 2027 - temporary**. Před zapnutím PF v doplňku ověřte vydání podpisu přímo při psaní zprávy a vyřešte [překryv s Exchange](exchange.md). Postup ověření popisuje [interní pilot](windows-pilot.md). Rozšíření na další zaměstnance vyžaduje schválení výsledku pilotu.
