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
- Aplikace požaduje pouze `openid` a `profile`. Přihlášení používá [autorizační kód s PKCE](https://learn.microsoft.com/en-us/entra/identity-platform/v2-oauth2-auth-code-flow). Nevyžaduje čtení ani odesílání pošty přes Graph.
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

## Hranice pilotu

Přístup správce k webu nemění přiřazení doplňku v Microsoft 365 ani pravidlo **HAGEMANN PF 2027 - temporary**. Před zapnutím PF v doplňku ověřte vydání podpisu přímo při psaní zprávy a vyřešte [překryv s Exchange](exchange.md). Postup ověření popisuje [interní pilot](windows-pilot.md). Rozšíření na další zaměstnance vyžaduje schválení výsledku pilotu.
