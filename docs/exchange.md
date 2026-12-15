# Přechod z pravidla Exchange na doplněk

Pilot se týká pouze účtu `ondrej.moravec@hagemann.cz`. Dokud správce nepotvrdí, že Exchange tomuto odesílateli PF nepřidává, ponechte `PF_EXCHANGE_CLEARED=false`. Jde o ruční potvrzení správce. Aplikace průběžně nesleduje změny pravidel.

Podpis přidaný až při přepravě zprávy chybí v Odeslané poště. U odpovědi navíc Exchange nedokáže zaručit vložení přímo pod nový text. Viz [omezení serverových podpisů](https://learn.microsoft.com/en-us/microsoft-365/admin/setup/create-signatures-and-disclaimers).

## Kontrola pouze pro čtení

V samostatné relaci PowerShellu přihlaste účet správce se čtecími oprávněními pro uvedené příkazy v tenantovi HAGEMANN. Provozní služba ani doplněk tato oprávnění nepotřebují. [Connect-ExchangeOnline](https://learn.microsoft.com/en-us/powershell/module/exchangepowershell/connect-exchangeonline) podporuje MFA. Výběr příkazů omezuje jejich import do relace, oprávnění určuje Exchange RBAC.

```powershell
Import-Module ExchangeOnlineManagement
Connect-ExchangeOnline -CommandName Get-TransportRule,Get-OrganizationConfig,Get-MailboxMessageConfiguration
try {
    .\scripts\Inspect-Pilot.ps1
} finally {
    Disconnect-ExchangeOnline -Confirm:$false
}
```

Skript používá také [Get-EXOMailbox](https://learn.microsoft.com/en-us/powershell/module/exchangepowershell/get-exomailbox) z modulu k ověření primární adresy. Vypíše vybrané vlastnosti bez těl zpráv, HTML podpisů a seznamů adres. Neprovádí přihlášení ani změny v Microsoft 365. Při chybě vrátí dostupnou část přehledu a skončí chybou. Hodnota `Unknown` vyžaduje ruční kontrolu.

- `RuleRead` se vztahuje pouze k názvu `HAGEMANN PF 2027 - temporary`. [Get-TransportRule](https://learn.microsoft.com/en-us/powershell/module/exchangepowershell/get-transportrule#-identity) může při neplatné identitě vrátit i jiná pravidla. Skript vyžaduje jediný přesný výsledek. `Read` znamená úspěšné načtení. Posuďte zvlášť `State`, `Mode`, období účinnosti včetně časového pásma a prioritu.
- `DirectPilotSmtpInFrom` a `DirectPilotSmtpInExceptIfFrom` kontrolují doslovnou adresu mezi odesílateli a ve výjimce. `PfUrlInDisclaimer` hledá adresu GIFu v akci pravidla. Záporný výsledek nevylučuje jiný zápis identity, skupinovou výjimku ani jinou adresu obrázku.
- [PostponeRoamingSignaturesUntilLater](https://learn.microsoft.com/en-us/powershell/module/exchangepowershell/set-organizationconfig#-postponeroamingsignaturesuntillater) s hodnotou `False` znamená povolený roaming v novém Outlooku pro Windows a na webu. `True` jej vypíná. Pro pilot přepínač neměňte. `AutoAddSignature` a `AutoAddSignatureOnReply` jsou pomocné údaje starší konfigurace. [Get-MailboxMessageConfiguration](https://learn.microsoft.com/en-us/powershell/module/exchangepowershell/get-mailboxmessageconfiguration) nezaručuje získání roamingových podpisů. Výchozí podpis pro oba druhy zpráv potvrďte přímo v každém klientovi.

## Před zapnutím PF

1. V [Exchange Admin Center](https://admin.exchange.microsoft.com/) otevřete **Tok pošty → Pravidla**. Zkontrolujte i případná další pravidla přidávající PF. Porovnejte podmínky, akce, výjimky, členství ve skupinách a způsob určení odesílatele (`SenderAddressLocation`). Posuďte interní i externí doručení, případnou plánovanou aktivaci a vypnutí až do konce kampaně.
2. Jestliže pravidlo může zasáhnout pilot, uschovejte před změnou úplnou konfiguraci v zabezpečeném úložišti mimo Git. Zkontrolujte, že výjimka nevyřadí žádnou další potřebnou akci pravidla. Po schválení změny správcem přidejte do **výjimek** pravidla pouze pilotní schránku přes **Odesílatel je tato osoba** ([ExceptIfFrom](https://learn.microsoft.com/en-us/powershell/module/exchangepowershell/set-transportrule#-exceptiffrom)). Pokud už výjimka tohoto typu existuje, doplňte adresu ke stávajícím hodnotám. Zachovejte ostatní výjimky, podmínky, pořadí a stav pravidla. Pro ostatní odesílatele se nic nemění.
3. Znovu porovnejte konfiguraci s původním stavem. [Propagace změn může trvat až 30 minut](https://learn.microsoft.com/en-us/exchange/security-and-compliance/mail-flow-rules/mail-flow-rules). S vypnutým PF v doplňku po schválení testovacích adres ověřte doručení pilotní zprávy bez PF uvnitř i mimo organizaci. Samotná Odeslaná pošta tento test nenahradí.
4. Teprve po vyloučení překryvu, ověření zálohy podpisu a omezení nasazení na pilot nastavte v prostředí serveru `PF_EXCHANGE_CLEARED=true`, restartujte službu a proveďte pilotní test s PF. Ve vlastním nově napsaném úseku musí být právě jeden obrázek PF při psaní, v Odeslané poště i v doručené kopii. Při dalších změnách pravidel vraťte přepínač na `false`, restartujte službu a zopakujte kontrolu.

## Ukončení a návrat

Při ručním ukončení nebo od 10. 1. 2027 00:00 v Praze (`2027-01-09T23:00:00Z`) nechte pilot vyňatý ze všech stále aktivních pravidel s PF. Ověřte novou zprávu i doručenou kopii bez PF. U rozpracovaných konceptů zkontrolujte již vložený obsah zvlášť.

Při předčasném návratu k serverovému PF nejprve zastavte klientské PF a ověřte jeho absenci na nových zprávách. Vyřešte otevřené koncepty s PF. Teprve pak smí správce po porovnání s uloženou konfigurací odebrat výhradně výjimku přidanou pro tento pilot. Při souběžné změně pravidla nejdřív vyřešte rozdíly. Ostatní zaměstnance do doplňku nezařazujte před schválením výsledků pilotu.
