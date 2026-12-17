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

Zelený údaj **Automaticky** potvrzuje spojení doplňku. Stav **Záloha** se mění samostatně. Při psaní doplněk nečte text zprávy ani původní podpis. Samotné přihlášení tedy žádnou zálohu nevytvoří.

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

## Hranice pilotu

Přístup správce k webu nemění přiřazení doplňku v Microsoft 365 ani pravidlo **HAGEMANN PF 2027 - temporary**. Před zapnutím PF v doplňku ověřte vydání podpisu přímo při psaní zprávy a vyřešte [překryv s Exchange](exchange.md). Postup ověření popisuje [interní pilot](windows-pilot.md). Rozšíření na další zaměstnance vyžaduje schválení výsledku pilotu.
