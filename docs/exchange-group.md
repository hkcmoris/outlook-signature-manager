# Výjimky Exchange pro členy skupiny Podpisy HAGEMANN

[Adaptér služby](../apps/server/src/roaming/groupExchange.ts) pouze ukládá požadavky. [Samostatná úloha](../scripts/windows/Sync-PfExceptions.ps1) provede jeden průchod v už připojené relaci Exchange Online PowerShell 7.2+. Skript se nikam nepřihlašuje. Tato část byla vyzkoušena místně s náhradou Exchange. Provozní ověření proti skutečnému pravidlu a doručeným kopiím zůstává samostatným krokem.

## Příprava

1. Vytvořte mimo Git na lokálním NTFS vyhrazený adresář s podsložkami z tabulky. Zakažte dědičnost širokých oprávnění. SYSTEM a určený správce mají plný přístup. Kořen vyžaduje jen průchod, žádný účet služby jej nesmí přejmenovat ani vyměnit. Nepoužívejte odkazy na složky ani sdílený webový adresář. Služba zveřejňuje hotový požadavek druhým pevným odkazem na tentýž soubor.
2. Úloze zpřístupněte samostatný soubor `roster.json` ze synchronizace skupiny pouze ke čtení. Soubor smí měnit jen synchronizační služba. Úloha kontroluje skupinu, identitu, přímé členství a stáří do 90 minut. Při vracení vlastní výjimky po odchodu nechává členství stranou, ale znovu ověřuje primární SMTP adresu a Entra ID schránky.
3. Pro běh vyhraďte relaci správce nebo oddělenou úlohu s předem připojenou službou. Potřebuje `Get-TransportRule`, `Get-EXOMailbox` a pro zápis jen `Set-TransportRule -Identity … -ExceptIfFrom …`. Upravte Exchange RBAC na minimální dostupný rozsah, včetně parametrů. Samotný výběr importovaných příkazů nenahrazuje RBAC. Oprávnění mohou v Exchange zasahovat širší okruh pravidel. Skript, parametry a přihlašovací prostředky úlohy chraňte před oběma službami Node. Neukládejte hesla zaměstnanců.
4. [Zkontrolujte pravidla a zálohujte úplnou konfiguraci](exchange.md#před-zapnutím-pf). Zajistěte jediného zapisujícího správce této konfigurace. Exchange přijímá v [ExceptIfFrom](https://learn.microsoft.com/en-us/powershell/module/exchangepowershell/set-transportrule#-exceptiffrom) celý seznam. Místní zámek zabraňuje souběhu úloh ve stejné složce. Zásah jiného správce mezi posledním čtením a zápisem Exchange nelze tímto zámkem vyloučit. Pokud nelze zajistit výhradní správu, nezapínejte úlohu.
5. Ověřte v připojené relaci pouze čtení příkazem `./scripts/windows/Sync-PfExceptions.ps1 -Inspect`. Výstup obsahuje identifikátor pravidla, počty a SHA-256 pevné konfigurace. Ověřte správný tenant, přesný název **HAGEMANN PF 2027 - temporary**, jednotlivé přímé odesílatele bez skupin či aliasů, datum konce a časové pásmo, akci s GIFem, výjimky, priority i ostatní pravidla. Schválený otisk uložte samostatně do parametrů úlohy. Nepřebírejte ho automaticky při každém běhu.

| Podsložka | Služba kampaně | Úloha Exchange |
| --- | --- | --- |
| `requests` | čtení a změny | pouze čtení |
| `receipts` | pouze čtení | čtení a změny |
| `state` | bez přístupu | čtení a změny |

Data obsahují pracovní adresy a identifikátory. Zálohujte je bezpečně jako celek. Uživatelé a klientský doplněk k nim nemají přímý přístup.

## Jeden průchod

V připojené relaci s předem schváleným otiskem a absolutními cestami spusťte následující příkaz. Pro průběžný provoz zajistěte opakování například po dvou minutách bez překryvu. Sledujte i návratové chyby úlohy.

```powershell
./scripts/windows/Sync-PfExceptions.ps1 -Directory $adresar -RosterPath $souborSkupiny -ApprovedFingerprint $schvalenyOtisk
```

- Každá operace má jednorázový UUID a dvojici OID a primární e-mail. Požadavky `<uuid>.exclude.json` a `<uuid>.revert.json` obsahují jen tato tři pole a akci. Odvolání se stejným UUID má trvalou přednost, i když ještě nedošlo k přidání. Nemažte požadavky ani potvrzení za běhu. Pro nové spuštění zvolte nové UUID.
- Skript očekává jediné aktivní pravidlo v režimu Enforce s přímou podmínkou From, volitelně také s FromScope nastavenou na InOrganization, jednou akcí s PF a pouze podporovanými výjimkami. Druhá podmínka je součástí otisku. Neznámé tvary adres či konfigurace zastaví zápis. Původní výjimky zůstanou cizí, stejně jako každá výjimka jiného úkolu. Mimo seznam From se žádná adresa nepřidává.
- Při prvním běhu se do `state/ledger.json` uloží seznam výjimek. Před zápisem se uloží záměr a očekávaný výsledek. Po zápisu následuje nové čtení celého seznamu i otisku pravidla. Po [nejméně 30 minutách na propagaci](https://learn.microsoft.com/en-us/exchange/security-and-compliance/mail-flow-rules/mail-flow-rules) musí úloha výsledek znovu potvrdit. Stejná bezpečnostní prodleva platí i u již existující výjimky nebo adresy mimo From. Potvrzení pro přepnutí platí méně než deset minut. Stav `ready` dokládá čtení konfigurace, účinek na skutečnou poštu ověřte samostatně. Během přechodu může PF dočasně chybět.
- Skript nepřidá novou výjimku, pokud do konce kampaně (`2027-01-09T23:00:00Z`) zbývá 30 minut nebo méně. Po ověřené obnově volá služba `revert` se stejným UUID. Při předčasném vypnutí PF jednotlivci ponechává služba výjimku až do konce pravidla. Při odchodu ze skupiny vrací vlastní výjimku po ověřené obnově i před koncem. Vrácení potvrzuje zpětné čtení konfigurace. Propagace změny do doručení může opět trvat až 30 minut.

## Výjimka pro jedinou schránku

Pro jednotlivé nasazení po ověření kopie použijte společně ID úlohy, přesnou primární adresu a ID uživatele z Entra. Předem zkontrolujte původní výjimky a zálohu pravidla stejně jako u celé fronty.

```powershell
./scripts/windows/Sync-PfExceptions.ps1 -Directory $adresar -RosterPath $souborSkupiny -ApprovedFingerprint $schvalenyOtisk -ExcludeJob $id -ExcludeEmail $adresa -ExcludeOid $oid
```

Tento režim zpracuje pouze uvedený požadavek na přidání výjimky. Při neshodě identity, odvolání, pozastavení nebo nedokončeném zápisu nepokračuje. Nevyřizuje odvolání ani neobnovuje potvrzení ostatních účtů. Po nejméně 30 minutách spusťte stejnou kontrolu s přístupem k Exchange jen pro čtení. Pro průběžnou správu, odvolání a řešení pozastavení slouží běžný průchod celou frontou.

## Ověření jedné schránky mimo seznam odesílatelů

Pro schránku mimo `From` použijte v relaci s přístupem k Exchange jen pro čtení následující příkaz. Předem ověřte, že pravidlo používá přímé adresy a že se na schránku nevztahuje jiné pravidlo s PF.

```powershell
./scripts/windows/Sync-PfExceptions.ps1 -Directory $adresar -RosterPath $souborSkupiny -ApprovedFingerprint $schvalenyOtisk -ExcludeJob $id -ExcludeEmail $adresa -ExcludeOid $oid -VerifyOutsideFrom
```

Přepínač `-VerifyOutsideFrom` vyžaduje shodnou totožnost, přímé členství a úplný seznam SMTP adres včetně primární z `Get-EXOMailbox -Properties EmailAddresses`. Pokud se kterákoli objeví ve `From` nebo `ExceptIfFrom`, případně úloha vlastní výjimku, ověření skončí chybou. V Exchange nic nezmění. Do místního deníku a potvrzení se zaznamená výsledek jen pro zadanou úlohu.

Po nejméně 30 minutách od první úspěšné kontroly všech adres zopakujte stejný příkaz. I při pozdější kontrole v celé frontě se pro tuto úlohu znovu ověří aliasy. Pro přepnutí platí stejná desetiminutová platnost potvrzení.

## Převod dříve vyloučeného pilota OM

Pro samostatnou kontrolu přidejte k příkazu výše `-ExistingPilotJob $id` s ID právě zadané úlohy. Do relace stačí připojit čtecí příkazy. Tento režim nezapisuje do Exchange. Vyžaduje ve frontě jediný požadavek na výjimku pro Ondřeje, odpovídající identitu a členství, přesný konec pravidla a podmínky From a FromScope. Už existující přímá výjimka se při dvou shodných čteních započítá nejdříve 30 minut po poslední změně pravidla podle `WhenChanged` z Exchange. Nové výjimky tímto režimem nevzniknou.

Potvrzení pro přepnutí platí deset minut. Bez pravidelného opakování kontroly administrace následně upozorní na potřebu znovu ověřit Exchange. Takové upozornění nezruší aktivní podpis ani automatický návrat na OM. Po skončení kampaně běžný průchod frontou potvrdí, že původní výjimka není ve vlastnictví kampaně, a ponechá ji beze změny.

## Výpadky a konflikty

Při výpadku ověřovacího čtení po potvrzeném zápisu úloha v příštím průchodu ověří výsledek před další změnou. Při nejasném výsledku příkazu (`pending.sent = false`), odlišné konfiguraci nebo nedostupném pravidle zastaví změny a souborem `receipts/suspended` pozastaví i nedávná potvrzení. Fronta dál přijímá odvolání. Při chybném jednotlivém požadavku se chyba uvede jen v jeho potvrzení.

Nejprve zastavte opakování úlohy, zajistěte zálohu deníku a porovnejte audit Exchange se stavem před zápisem, požadovaným výsledkem a aktuálním pravidlem. Nelze-li prokázat autorství změny, výjimku ponechte a vyřešte případ ručně. Neobnovujte naslepo celý seznam. Po doloženém úspěchu příkazu může správce v zálohovaném deníku opravit `pending.sent` na `true`, aby další průchod ověřil očekávaný výsledek. Jen při doloženém neprovedení příkazu a nezměněném původním seznamu lze vynulovat `pending` na `null`. Znovu spusťte kontrolovaný průchod. Při úspěchu se pozastavení odstraní samo. Pokud bylo pravidlo vypnuto nebo smazáno, zůstává dokončení úklidu na správci.

