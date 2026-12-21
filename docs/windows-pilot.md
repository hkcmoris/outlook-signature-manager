# Interní pilot HAGEMANN

## Připravené přepnutí výchozích podpisů u Lucie 17. 12. 2026

V [administraci](admin.md#výchozí-podpis-lucie-do-konce-kampaně-pf-2027) je pro Lucii k dispozici volba **Nastavit PF jako výchozí**. Při nasazení jsme zkontrolovali čtyři archivované verze, shodu tří původních podpisů, obsah kopie s jedním PF a obě volby **MTZ podpis**. Potvrzovací dialog jsme otevřeli a zavřeli bez zadání požadavku.

Ve 14:38 přibyla Lucie jako třetí výjimka `ExceptIfFrom` pravidla **HAGEMANN PF 2027 - temporary**. Ostatní výjimky, 42 odesílatelů, akce, priorita a čas konce se při zpětné kontrole shodovaly. Přepnutí může proběhnout nejdříve po 15:08:09 pražského času. Účinnost na doručené poště jsme netestovali. Do aktivace může pošta z této schránky odcházet bez PF.

Ve 14:44 potvrdil Microsoft Graph osobní souhlas `Principal` pouze pro Lucii, aplikaci **HAGEMANN Outlook Signatures - pilot** a delegované `MailboxSettings.ReadWrite` prostředku Office 365 Exchange Online. Použili jsme stávající oprávnění správce přes Azure PowerShell. Nástroji Microsoft Graph Command Line Tools nebyl udělen nový souhlas. Po ověřené obnově je nutné osobní souhlas samostatně odebrat.

Spuštění, obnovení přístupu bez otevřeného klienta, přechod přes půlnoc, ruční ukončení, restart služby a konflikt pokrývají místní testy s náhradou Microsoftu. Skutečná obnova přístupu se prověří až na začátku aktivace před zápisem. Předchozí krátká zkouška níže používala jednorázový přístup.

## Zkouška roamingového podpisu u Lucie 17. 12. 2026

Z [administrace](admin.md#jednorázová-zkouška-zápisu-pf-u-lucie) jsme přes přihlášení Lucie v Outlooku na webu vytvořili čtvrtý podpis **MTZ podpis PF 2027**. Před testem byl pro obě volby nastaven **MTZ podpis**. Po obnovení Edge se nová varianta objevila v nastavení. První kontrola nepovolila přepnutí výchozích voleb, protože Outlook přidal obal HTML, přeformátoval styly a změnil interní atributy. Ověřili jsme původní text, logo, odkaz a právě jedno PF. Zpětný import po odebrání dočasného oprávnění ve 14:01 potvrdil čtyři podpisy. Původní tři zůstaly beze změny.

Po úpravě porovnání a obnovení dočasného osobního souhlasu jsme spustili test se stejnou kopií. Ve 14:07 služba potvrdila, že **MTZ podpis PF 2027** je výchozí pro nové zprávy i odpovědi a přeposílání. Po obnovení Edge se v nové zprávě bez příjemců automaticky zobrazil původní podpis s logem, jedním odkazem a jedním obrázkem z `https://hagemann.cz/pf/pf.gif` o rozměru 600 × 240 px pod osobním podpisem. Pod obrázkem nebyl textový odkaz. Nabídka podpisů označila novou variantu jako vybranou. Obě volby jsme potvrdili i přímo v nastavení Outlooku.

Ve 14:10:03 služba potvrdila automatickou obnovu obou voleb na **MTZ podpis**. Po odebrání dočasného osobního souhlasu pro zápis se ve 14:10:33 opět podařilo běžné čtení. Všechny tři originály byly shodné se zálohou, čtvrtá kopie zůstala zachovaná. V obnoveném Edge měl nový prázdný koncept automaticky vybraný původní podpis s logem bez PF. Obě obnovené volby byly vidět v nastavení. Dříve uložený koncept z doby zkoušky si PF ponechal.

Pravidla Exchange se neměnila. Zkouška nezahrnovala odeslání, doručení, mobilní aplikaci ani samostatnou odpověď na přijatou zprávu. Klientskou konfiguraci jsme v Edge pouze kontrolovali. Předčasné ukončení, částečný zápis a souběžná úprava byly testované v simulaci.

## Skupinový import 17. 12. 2026

Ve 13:35 pražského času se na WIN-ABRA po záloze obou služeb zapnulo [čtení pro přímé členy skupiny Podpisy HAGEMANN](admin.md#nastavení-skupinového-importu). Synchronizace potvrdila 36 přímých členů a 37 zobrazených schránek. Samostatně přiřazená schránka formulářů byla mimo skupinu. Porovnání obsahu tabulek publikovaných verzí, účtů, schválení, nastavení a přiřazení kampaně před a po nasazení potvrdilo shodu. Shodný zůstal i soubor doplňku v Outlooku. K úpravám nastavení schránek, pravidel Exchange ani oprávnění v Entra nedošlo.

Ve 13:37:13 přijal server automatické hlášení z Luciina webového Outlooku v Edge. Ve 13:37:14 potvrdil nové přečtení tří podpisů bez duplicitní kopie. Původní podpis byl viditelný bez PF. Zpráva bez příjemců zůstala v Konceptech. Ve 13:39 měly dvě schránky úplnou kopii, dalších 34 čekalo na automatické spuštění a žádná nehlásila chybu. Dřívější kontakt doplňku neposkytuje přihlášení pro nový import.

Na serveru proběhla kontrola integrity a samostatný test čtečky a komponent administrace. Zobrazil se přehled 36 členů, pět náhledů s obrázky a čtyři výchozí volby. Přes HTTPS se načetlo nové sestavení a anonymní požadavky na přehled i detail skončily HTTP 401. Přihlášená stránka administrace nebyla součástí tohoto testu.

## Automatické čtení 17. 12. 2026

V Edge na `outlook.cloud.microsoft` v již přihlášené schránce `ondrej.moravec@hagemann.cz` spustilo tlačítko **Nové** ve 12:31:14 pražského času doplněk. V editoru se původní pozdrav změnil na přání příjemného konce roku a vedle loga se objevil obrázek PF. Služba potvrdila automatické spuštění a vložení podpisu. V 12:31:15 dokončila [čtení cloudových podpisů](admin.md#cloudové-podpisy-v-outlooku) bez dalšího přihlášení či potvrzení. Uživatel této registraci dříve udělil osobní souhlas s `MailboxSettings.Read`.

Archiv byl před zkouškou prázdný. Vznikla jedna kopie pro jediný účet. Kontrolní součet obou výchozích voleb a všech pěti částí se shodoval s předchozím ručním načtením. Pro nové zprávy i pro odpovědi a přeposílání byl zvolen **OM**.

| Podpis | Znaků HTML | Znaků prostého textu | Znaků RTF | Vložených obrázků v náhledu |
| --- | ---: | ---: | ---: | ---: |
| OM | 14 184 | 194 | 100 673 | 1 |
| PF26 | 311 275 | 205 | nedodáno | 1 |

Čtečka a komponenta administrace na WIN-ABRA při samostatném testu vykreslily oba náhledy i obě volby. Na HTTPS byla ověřena nová verze webu a odmítnutí nepřihlášeného přístupu. Přihlášené zobrazení správce nebylo součástí tohoto testu. Platnost pilotního certifikátu pro delegovanou výměnu končí 17. 3. 2027 ve 12:12:58 pražského času.

Přímé otevření samostatného editoru přes `outlook.office.com` při prvním pokusu ponechalo původní OM. V desktopovém Outlooku se automatické čtení při této zkoušce nepotvrdilo. Příčinu nelze z čítačů určit. Zprávy se neodesílaly, nastavení schránky, schválená verze a Exchange zůstaly beze změny. Výsledek neprokazuje funkčnost na mobilu, mimo firemní síť ani bez dřívějšího souhlasu.

### Druhá schránka bez souhlasu ke čtení

U `lucie.kobakova@hagemann.cz` se před zkouškou u pilotní registrace nenašel žádný osobní souhlas. Organizační souhlas zahrnoval jen `openid` a `profile`. V přihlášeném Outlooku na webu v Edge se při otevření nové zprávy načetl doplněk a v editoru byl viditelný původní podpis. V 12:54:05 pražského času zaznamenala Entra při přihlášení Office k doplňku [AADSTS9002341](https://learn.microsoft.com/en-us/entra/identity-platform/reference-error-codes). Při druhém otevření se načetlo HTML i JavaScript, ale nepřišlo ověřené automatické hlášení.

Do 13:05 se čas připojení v adresáři nezměnil a v archivu nevznikl záznam o pokusu ani kopie. Tyto dvě zprávy tedy neověřily vydání delegovaného oprávnění. Stav připojení z předchozího dne k tomu nestačí.

Po potvrzení přihlášení Office služba ve 13:09:16 zaznamenala ruční ověření. Ve 13:10:37 se při otevření nové zprávy bez příjemců automaticky ověřila Luciina identita a spustil se [jednorázový test](admin.md#jednorázová-zkouška-bez-osobního-souhlasu). Microsoft při žádosti o delegovaný token pro `https://outlook.office.com/MailboxSettings.Read` vrátil [AADSTS65001](https://learn.microsoft.com/en-us/entra/identity-platform/reference-error-codes). Před pokusem i po něm chyběl osobní i organizační souhlas pro toto oprávnění.

Služba uložila stav **Chybí souhlas**. K dotazu na seznam podpisů, jejich obsah ani výchozí volby nedošlo. Počet uložených kopií byl nula. Původní podpis byl v editoru viditelný, zpráva zůstala v Konceptech. Jednorázový pokus byl vyčerpán a další zpráva jej nezopakuje.

### Ověření organizačního souhlasu

17. 12. ve 13:17 pražského času byl u pilotní aplikace rozšířen stávající organizační souhlas pro Microsoft Graph o delegované `MailboxSettings.Read`. Entra před i po opakovaném testu potvrdila, že Lucie pro tuto aplikaci nemá osobní souhlas. Její jednotné přihlášení Office už bylo potvrzené.

Ve 13:19:55 při otevření nové zprávy v Edge server zaznamenal automatické spuštění. Ve 13:19:56 vznikla jedna neměnná kopie se třemi podpisy. Každý obsahoval HTML, prostý text a jeden vložený obrázek. RTF nebylo dodáno. Pro obě výchozí volby byl zvolen stejný podpis. Kontrolní součet souhlasil. Na WIN-ABRA při samostatném testu čtečky a komponenty správy vznikly tři náhledy včetně obrázků a zobrazily se obě výchozí volby. Test nezahrnoval přihlášenou stránku správce. Zpráva zůstala v Konceptech. U ostatních členů skupiny se import nezapnul.

## Stav 16. 12. 2026

**Doplněk vkládá PF 2027 pouze pro `ondrej.moravec@hagemann.cz`.** Pro ostatní odesílatele zahrnuté v pravidle Exchange zůstává způsob přidávání PF beze změny. V administraci je pilotovi přiřazena ověřená verze 3 bez konfliktu. Ta je zároveň zálohou pro návrat po kampani. Místní výchozí podpis OM ani osobní kopie doplňku se neměnily. Pro další zaměstnance je schválena distribuce, synchronizace a evidence aktivací bez změny podpisů.

### Synchronizace a měření od 16:38

Po přidání dalších šesti účtů a schválení oprávnění proběhlo [nasazení automatické synchronizace](admin.md#synchronizace-skupiny-a-aktivace). Server přečetl 36 členů přes Graph. S přímými piloty zobrazí 37 unikátních schránek. Všech 37 párů ID a adresy odpovídalo Exchange Online. Noví členové jsou jen ke čtení. Uživatelé mimo piloty popsané níže se od této chvíle při psaní ověřují tichým přihlášením Office. Původní verze bez přihlášení u běžných účtů je historická.

První pokus byl automaticky vrácen, protože výpočet kontrolního součtu narazil na zámek živé databáze. Opakované nasazení s kontrolou přes SQLite proběhlo úspěšně. Obsah všech tabulek podpisů souhlasil se zálohou. V 16:39:20 se při nové zprávě ve webovém Outlooku u osobního pilota zobrazila verze 3 s jedním PF a v nové evidenci přibyl ověřený automatický kontakt. Zpráva nebyla odeslána. Starší souhrnné počty se nepřevádějí na individuální záznamy.

V přihlášené administraci filtry ukázaly 1 automatické spuštění, 0 pouze ručních a 36 čekajících schránek. Detail slovenské schránky byl jen ke čtení. Jde o první pozorování po nasazení. Aktuální hodnoty ukazuje živá administrace.

### Ruční kontrola přihlášení od 18:51

U běžného člena skupiny v Edge se při psaní a při ručním pokusu objevila v Entra dvě přerušení s kódem `AADSTS9002341`. Panel zobrazil obecnější chybu `sso-13006`. Identita v synchronizaci odpovídala přihlášení. Na WIN-ABRA proběhla se zálohou výměna samotného `runtime.js`. HTTPS přes IIS vrátilo shodný soubor. Manifest a způsob automatického spouštění zůstaly stejné.

Po zavření a otevření panelu v téže zprávě už tlačítko **Ověřit připojení** zobrazilo skutečnou výzvu Microsoftu **Pokračovat v přihlašování?** Ta se týká i dalších aplikací a služeb Microsoftu. Rozhodnutí ponechte uživateli v jeho vlastním pracovním profilu. Zobrazení výzvy ještě nedokládá vydání tokenu ani automatické spuštění. Viz [kontrola přihlášení](admin.md#doplněk-je-vidět-ale-schránka-čeká-na-potvrzení).

### Distribuce doplňku bez změny podpisů

Následující záznam zachycuje dřívější stav před zapnutím evidence aktivací.

V 16:00 byl na WIN-ABRA se zálohou vyměněn pouze `runtime.js`. Kontrolní součet souboru vydaného přes IIS odpovídal sestavení. Manifest zůstal ve verzi 1.0.1.0. Při psaní i při ručním vyvolání kontroluje skript pole Od. Mimo osobní pilot a formuláře nežádá přihlášení Office, nevolá API pro podpisy ani diagnostiku a nemění zprávu. V ručním panelu vysvětlí, že centrální podpis dosud není zapnutý. K načtení samotného skriptu musí mít Outlook přístup do interní sítě. Souhrnné počty HTML a JS nedokládají instalaci u jednotlivých uživatelů.

V 16:02 vznikla v Exchange Online uzavřená poštovní bezpečnostní skupina **Podpisy HAGEMANN** (`podpisy-outlook@hagemann.cz`). Po ruční kontrole seznamu se znovu ověřila shoda všech 30 přímých jmenných účtů včetně osobního pilota. V 16:06 už [Integrované aplikace](https://admin.cloud.microsoft/#/Settings/IntegratedApps) hlásily dokončení aktualizace pro Outlook. V uloženém seznamu je skupina i obě původní přímá přiřazení pro osobní pilot a formuláře. Celkem jde o 31 různých schránek, z toho 29 nových. Při odebrání skupiny z přiřazení zůstanou oba piloty přiřazeny přímo.

V simulaci 29 nových adres proběhlo 116 událostí bez žádosti o token, volání API nebo zápisu podpisu. Zkouška používala sestavený skript a náhradu Office.js. U jednotlivých zaměstnanců zatím není ověřeno doručení do Outlooku. [Microsoft uvádí 24 až 72 hodin](https://learn.microsoft.com/en-us/microsoft-365/admin/manage/manage-deployment-of-add-ins) pro zobrazení na pásu karet a případnou potřebu znovu spustit Outlook.

Členství ve [skupině v Microsoft 365](https://learn.microsoft.com/en-us/microsoft-365/admin/manage/test-and-deploy-microsoft-365-apps#user-and-group-assignments) řídí distribuci. Nevytváří záznamy ve správě podpisů, neimportuje původní podpisy a nemění výjimky Exchange. Přístup k podnikové aplikaci v Entra se přiděluje samostatně. [Skupinové přiřazení v Entra](https://learn.microsoft.com/en-us/entra/identity/enterprise-apps/assign-user-or-group-access-portal) vyžaduje P1 nebo P2.

Před aktivací další schránky je třeba rozšířit podporu účtů v administraci, na serveru i v doplňku, svázat přihlášenou identitu s adresou a ověřit zálohu pro nové zprávy i odpovědi. Samotné doplnění adresy do klientského filtru nestačí. Server samostatně kontroluje identitu, vydává podpis jen oprávněnému uživateli a pro formuláře zatím jen eviduje aktivaci. Před zapnutím PF platí [postup ověření a přepnutí](#ověření-a-přepnutí).

### Výsledky provozní zkoušky

Časy jsou v pásmu Europe/Prague. Všechny tři schválené zprávy směřovaly výhradně z pilotní schránky do téže schránky.

| Krok | Pozorování |
| --- | --- |
| Outlook na webu v Edge | Po povolení přístupu webu Outlooku do místní sítě se při psaní automaticky vložila verze 3. Služba potvrdila vydání i zápis. |
| Nový Outlook pro Windows 1.2026.1201.200 | V relaci spuštěné v 10:50 zůstával OM. Po úplném zavření a spuštění ve 14:18 automaticky naskočila verze 3 u nové zprávy i odpovědi. Přesná příčina uvnitř klienta se nezjišťovala. |
| Exchange ve 14:22 | Po ověření obou variant vznikla záloha pravidla mimo Git. Přibyla jediná výjimka `ExceptIfFrom` pro pilota. Zpětné čtení potvrdilo původní seznam 42 odesílatelů, prioritu 39, akci s GIFem i původní výjimku pro vzor v předmětu nebo těle. |
| Kontrola ve 14:25 | Před zapnutím klientského PF obsahovala doručená zpráva verzi 3, logo 247 × 61 a dva odkazy bez PF. Poté byl na WIN-ABRA v obou službách nastaven `PF_EXCHANGE_CLEARED=true`. Po restartu bylo přes webovou správu přiřazeno PF jedinému účtu. |
| Nová zpráva a koncept | Ve Windows se pod kontakty zobrazilo jedno PF bez textového odkazu. Po uložení, zavření a opětovném otevření v Edge zůstalo jedno logo, dva odkazy a jedno PF 600 × 240. |
| Odeslání ve 14:32 a odpověď ve 14:33 | V Edge bylo v obou složkách, Doručená pošta a Odeslaná pošta, jedno PF v každém novém podpisu. V odpovědi bylo další PF jen za oddělovačem citované zprávy. Veřejný GIF má 40 snímků. |

Před přepnutím se v souhrnných čítačích jednou objevil časový limit. Záznam nelze přiřadit konkrétnímu zařízení. Po restartu služeb ukázala kontrola ve 14:34 tři vydané podpisy a tři potvrzené zápisy (dvě nové zprávy a jedna odpověď) bez chyby.

**Simulace konce kampaně** na WIN-ABRA použila skutečnou verzi 3 jen pro čtení a samostatnou databázi v paměti. Nová zpráva, odpověď i přeposlání obsahovaly milisekundu před koncem jedno PF. Od `2027-01-09T23:00:00Z` se vracela přesná verze 3 bez PF. Staré koncepty se automaticky nepřepisují.

**Meze zkoušky.** V provozu se neověřoval klasický Outlook, změna na jiného odesílatele, externí doručení, výpadek služby ani skutečné uplynutí termínu. Externí adresát nebyl pro test schválen.

### Zkouška aktivace pro formuláře

16. 12. 2026 přibyl v Microsoft 365 → Integrované aplikace → Podpisy HAGEMANN pouze účet `formulare@hagemann.cz`. Ve výběru jsou dvě adresy včetně původního pilota. V Entra má schránka formulářů výchozí přístup k doplňku. V novém Outlooku je vedená jako samostatný účet Microsoft 365. Tento postup nevyžaduje delegaci osobnímu účtu. Formuláře zůstaly v pravidle Exchange bez výjimky.

Přiřazení v Microsoft 365 ještě nezpůsobí spuštění v neotevřené schránce. [Událost v Outlooku](https://learn.microsoft.com/en-us/office/dev/add-ins/outlook/autolaunch) vyžaduje vytvoření zprávy, odpovědi, přeposlání nebo změnu odesílatele. Samostatné volání Graphu nebo SMTP z webu ji nevyvolá. [Get-App -Mailbox](https://learn.microsoft.com/en-us/powershell/module/exchangepowershell/get-app#-mailbox) nezobrazuje nasazení přes Integrované aplikace.

V 15:11 byla na WIN-ABRA zapnuta diagnostika. IIS následně vydal stejný skript jako ověřené sestavení. Manifest zůstal ve verzi 1.0.1.0. Pro první zapnutí slouží v připojené relaci Exchange Online příkaz `.\scripts\windows\update-pilot-runtime.ps1 -Stage $stage -Client $env:ADDIN_CLIENT_ID -EnableFormsProbe -WhatIf`. Bez `-WhatIf` skript při aktivním PF zálohuje soubory včetně konfigurace, doplní ID schránky získané přes `Get-EXOMailbox` a restartuje službu doplňku. Opakované zapnutí odmítne.

Nový Outlook zobrazil v **Účty → Podpisy** pro formuláře prázdný seznam a u obou výchozích variant „Zatím žádný podpis“. Z tohoto pozorování nelze vyvozovat nastavení jiných klientů. Po schválení samotného PF byla ve správě uložena neměnná verze 1 „Bez podpisu“ ve skupině Web. Nové zprávy i odpovědi a přeposlání mají hodnotu `null`. Účty s chybějící zálohou se dál přeskakují.

Při odpovědi i po běžném restartu a otevření nové zprávy v 15:40 chyběly u formulářů v nabídce Aplikace položky doplňku. Do 15:40:58 nepřišel na server požadavek na HTML ani na podpis. Žádná zpráva se neodeslala. [Microsoft uvádí možnou prodlevu distribuce](https://learn.microsoft.com/en-us/microsoft-365/admin/manage/manage-deployment-of-add-ins?view=o365-worldwide). Samotná prodleva tím není prokázána.

Při nastavení `ADDIN_PROBE_OID` v konfiguraci služby doplňku ověří server samostatně objekt účtu formulářů v tokenu Office i adresu v poli Od. Do přepnutí vrací HTTP 204 a ponechá editor beze změny. Výběr adresy formulářů pod identitou původního pilota neprokazuje aktivaci druhého účtu. Před odesláním pod jinou adresou vždy zkontrolujte podpis, který už v konceptu byl.

Příkaz `.\scripts\windows\check-pilot.ps1` čte z WIN-ABRA dvě počítadla v paměti od startu služby. `probe-auto` počítá požadavky označené doplňkem jako automatické a `probe-manual` pokusy po stisku tlačítka. Přihlášení do portálu ani otevření samotného panelu se nepočítá. Čísla potvrzují požadavek s ověřenou identitou, nikoli vložení podpisu. Nula může znamenat také starší kopii skriptu, nedostupnou síť nebo selhání SSO. Restart hodnoty vynuluje. Pravidelné hlášení zůstává souhrnné.

#### Ověření a přepnutí formulářů

1. Ve správě otevřete **Schránky → Formuláře HAGEMANN**. Ověřte verzi 1 a počty od spuštění služby. V novém Outlooku založte novou zprávu z této schránky bez příjemců, neodesílejte ji a zvolte ve správě **Obnovit přehled**. Sledujte přírůstek v položce **Automaticky**. [Opětovné otevření konceptu událost nespustí](https://learn.microsoft.com/en-us/office/dev/add-ins/develop/event-based-activation). Pokud služba měření neodpoví, přehled oznámí nedostupnost.
2. Teprve po ověření automatického spuštění vyřešte [překryv s Exchange](exchange.md). Výjimka pro celou adresu by se týkala také webové pošty odeslané mimo Outlook. Přítomnost alternativního textu na obrázku sama nezaručuje splnění podmínky v pravidle. Před změnou rozhodněte o zajištění webové pošty.
3. Pouze po ověření přechodu nastavte `PF_FORMS_EXCHANGE_CLEARED=true` v obou službách, restartujte je a přiřaďte PF schránce nebo skupině Web. Osobní přepínač `PF_EXCHANGE_CLEARED` toto nenahrazuje. Nové zprávy i odpovědi pak dostanou pouze jeden blok GIF 600 × 240 bez textového odkazu. Při obnově, ručním ukončení nebo od 10. 1. 2027 00:00 v Praze vrací doplněk pro nové zprávy a odpovědi HTTP 204. Již vložený obsah konceptů zůstane zachován.

V 15:42 byl přes `-RefreshFormsProbe` aktualizován kód služby beze změny manifestu a konfigurace. V 15:44 proběhlo zálohování správy a databáze na WIN-ABRA. Po zapnutí `ADMIN_FORMS_PILOT=true` má databáze revizi 7 a dva účty. Historie, schválená verze i přiřazení původního pilota zůstaly shodné se zálohou. Povolení PF pro formuláře zůstalo vypnuté. Při obnově zachovejte registraci v administraci spolu s databází, starší verze administrace vyžaduje jen jeden účet.

### Průběh nasazení před přepnutím

- Pilot je omezen na `ondrej.moravec@hagemann.cz`. V Entra je registrovaná aplikace **HAGEMANN Outlook Signatures - pilot** pouze pro tenant HAGEMANN. Podniková aplikace vyžaduje přiřazení a má jediného uživatele s výchozím přístupem. Jeho objektové ID odpovídá účtu Outlooku. Další kontrolu dělá API podle identity uživatele a skutečné adresy odesílatele.
- Entra přijala `api://outlook.hgmann.local/<client-id>` pro tokeny v2. Office má předběžnou autorizaci jen pro delegovaný rozsah `access_as_user`. Schválený souhlas správce s `openid` a `profile` platí pro organizaci. Registrace nemá tajný klíč ani oprávnění ke čtení či odesílání pošty přes Graph. Podrobnosti uvádí [registrace Office SSO](https://learn.microsoft.com/en-us/office/dev/add-ins/develop/register-sso-add-in-aad-v2).
- V centru správy Microsoft 365 proběhla validace XML i nasazení **Podpisy HAGEMANN** verze 1.0.0.0. Průvodce dokončen, stav aplikace OK, v přiřazení pouze Ondřej Moravec. Oprávnění Office `ReadWriteItem` slouží ke změně aktuální zprávy. Spouštěče jsou nová zpráva včetně odpovědí a změna odesílatele. Žádná událost při odesílání.
- 16. 12. v 10:57 správce ověřil verzi podpisu 3. Obě varianty vybírá i čtečka pilotní služby. Při zkoušce v paměti odpovídala nová zpráva, odpověď i přeposlání před termínem ověřené verzi s jediným PF a od termínu stejné verzi bez PF. Databáze zůstala beze změny. Výchozí podpis OM v Outlooku je samostatný a při nedostupnosti doplňku má dál původní znění.
- V 11:10 se na WIN-ABRA nasadila verze doplňku **1.0.1.0** se stejnou identitou a oprávněními. Microsoft 365 potvrdil aktualizaci. V 11:11 při nové zprávě na webu zůstal nativní podpis. Počty HTML, JS, vydaných podpisů ani potvrzení zápisu nevzrostly. V sekci spravované organizací v Outlooku se doplněk v tu chvíli nezobrazoval. [Microsoft uvádí](https://learn.microsoft.com/en-us/microsoft-365/admin/manage/centralized-deployment-faq) až 24 hodin u první instalace a 72 hodin u změny. Z těchto údajů samotných nelze určit příčinu.
- [Distribuce Office doplňků](https://learn.microsoft.com/en-us/microsoft-365/admin/manage/manage-deployment-of-add-ins) může být opožděná. Při prvním otevření nové zprávy po nasazení na webu bylo vidět jedno logo 247 × 61 a dva odkazy v osobním podpisu bez PF. Ani po obnovení nepřibyl při psaní požadavek na server. Přítomnost nativního podpisu sama nepotvrzuje spuštění doplňku.
- Při první kontrole bylo pravidlo **HAGEMANN PF 2027 - temporary** ve stavu Enabled, Enforce, s prioritou 39. Ve 42 přímo vybraných odesílatelích byl i pilot. Do ověření vložení obou variant byl klientský blok PF vypnutý.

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

V nové zprávě nejprve ověřte automatickou aktivaci bez klikání na příkazy. U běžných členů skupiny pak lze [ověřit připojení bez změny podpisu](admin.md#doplněk-je-vidět-ale-schránka-čeká-na-potvrzení). Pro osobního pilota lze zkusit **Aplikace → Podpis HAGEMANN → Vložit ověřený podpis**. Panel při otevření nezasahuje do zprávy. Tlačítko vložení nahrazuje podpis v aktuální zprávě a vypisuje výsledek nebo fázi chyby. Úspěšné načtení zvyšuje `Signature`, ale ruční vložení neposílá `applied-new` ani `applied-reply`. Ruční úspěch nestačí k přechodu z Exchange.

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

### Když se ve webovém Outlooku zobrazí tlačítko, ale služba nevidí požadavek

16. 12. odpoledne už webový Outlook u pilota uváděl **Podpisy HAGEMANN** jako povinný doplněk správce. Při psaní se zobrazil příkaz **Podpis HAGEMANN**. Otevření nové zprávy v aktivním okně Edge zobrazilo výzvu webu `outlook.cloud.microsoft` k přístupu k zařízením v místní síti. Do té doby se čítače při psaní nezměnily. Stejná adresa doplňku otevřená samostatně v Edge se načetla a zvýšila pouze HTML a JS.

1. Přepněte přímo do okna pracovního Edge s Outlookem. Ujistěte se, že je vybraný pilotní účet. Ověřte, zda v adresním řádku není výzva **Přístup k jiným zařízením ve vaší místní síti**. Před rozhodnutím zkontrolujte přesnou doménu webového Outlooku. [Oprávnění v Edge](https://learn.microsoft.com/en-us/deployedge/ms-edge-local-network-access) umožňuje webu přístup i k dalším cílům v síti. Nejde o výjimku jen pro server podpisů.
2. Po rozhodnutí uživatele zaznamenejte čítače a v nově načtené kartě vytvořte prázdnou zprávu. Ověřte aktuální pozdrav a nárůst čítačů. Kontrola musí oddělit dostupnost souborů od úspěchu přihlášení a vložení podpisu. Samotné otevření uloženého konceptu automatické vložení nespustí.
3. V novém Outlooku pro Windows uložte rozpracované zprávy, úplně zavřete aplikaci a spusťte ji znovu. Při zkoušce vytvořte novou zprávu a novou odpověď. Původní OM může být vidět krátce před načtením schválené verze. Když zůstane zobrazený, zkontrolujte čítače a přístup k internímu HTTPS z firemní sítě nebo VPN.

## Serverová kontrola bez zapnuté pracovní stanice

Úloha `HagemannOutlookPilot-Checks-202612` na WIN-ABRA má tři jednorázová spuštění 17., 18. a 19. prosince 2026 v 11:15 pražského času. Vytvořil ji skript `scripts/windows/schedule-pilot-checks.ps1`. Zkušební běh 16. prosince skončil kódem 0. Po třetím termínu nejsou naplánovaná další spuštění.

Úloha běží jako LOCAL SERVICE bez přihlášení zaměstnance. Kontroluje shodu SHA-256 manifestu na IIS s verzí 1.0.1.0 a čte místní souhrnné čítače. Výsledky připisuje do `C:\ProgramData\HagemannOutlookChecks202612\kontroly.txt`. Správce je z firemní sítě přečte na `\\WIN-ABRA\c$\ProgramData\HagemannOutlookChecks202612\kontroly.txt`. Skript v samostatném adresáři má tento účet pouze ke čtení a spouštění, zápis má povolený do souboru výsledků.

Úloha se nepřihlašuje do Microsoft 365, neotevírá Outlook, neodesílá upozornění a nemění pravidla. Hodnoty se počítají od posledního spuštění služby a po restartu se vynulují. Pokud uživatel nepíše, chybějící potvrzení neříká, zda se doplněk do té doby doručil. Před přepnutím stále proveďte řízený test v Outlooku.

## Ověření a přepnutí

1. V kořeni projektu spusťte `.\scripts\windows\check-pilot.ps1`. Zaznamenejte čas spuštění služby a hodnotu Signature. Otevřete v Outlooku novou zprávu z pilotního účtu, počkejte na dokončení aktivace a kontrolu zopakujte. Čítače jsou v paměti od startu služby. Počítají jen požadavky z IIS. Neobsahují uživatele, text, URL ani token. Při změně času startu pořiďte nový výchozí stav. Samotné HTML a JS lze načíst ručně. **Teprve nárůst Signature při psaní** znamená úspěch ověřeného API. Denied znamená HTTP 401, Skipped 204, Failed další neočekávaný stav. Pro přechod na klientské PF musí při kontrolované zkoušce přibýt také potvrzení `applied-new` a `applied-reply`. Porovnejte obě varianty v editoru s ověřenou verzí.
2. Teprve poté proveďte [přechod v Exchange](exchange.md). Změňte pouze výjimku odesílatele pro pilotní účet. S aktivací PF vyčkejte, až je vyloučen překryv.
3. Po potvrzeném vyloučení pilotního odesílatele nastavte na WIN-ABRA `PF_EXCHANGE_CLEARED=true` v `HagemannOutlookPilot\app\pilot.env` a `HagemannOutlookAdmin\app\admin.env` pod `C:\ProgramData`. Restartujte obě služby a ve webové správě přiřaďte kampaň jen ověřenému pilotovi. Web upravuje živou databázi. Po převzetí správy webem skript `publish-signature.ps1` blokuje přepsání databáze místní kopií.
4. Porovnejte novou zprávu, odpověď, znovu otevřený koncept, Odeslanou poštu a doručenou kopii. Oddělte PF citované z historie od aktuálního podpisu. Schválené testy z 16. 12. už byly odeslány. Ostatní zaměstnanci a odesílání externím adresátům zůstávají mimo pilot.
5. Pro ruční konec ukončete kampaň ve webové správě a vyřešte případný konflikt. Změnu služba uvidí při dalším požadavku. Nouzově nastavte `PF_EXCHANGE_CLEARED=false` v obou souborech a restartujte nejprve `HagemannOutlookPilot`, pak `HagemannOutlookAdmin`. Po vypnutí ověřte nový koncept. Dříve uložené zprávy služba nemění.
