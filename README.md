# HAGEMANN · správa podpisů Outlooku

MVP pro Microsoft 365 spravuje ověřené osobní podpisy a samostatnou kampaň PF 2027. Doplněk Office.js při psaní nastaví celý podpis včetně případného PF. Bez ověřené zálohy doplněk do zprávy nezasáhne. Běžný provoz nemění nastavení schránky. Samostatně lze povolit [jednorázovou zkoušku zápisu roamingové kopie u Lucie](docs/admin.md#jednorázová-zkouška-zápisu-pf-u-lucie) s návratem obou voleb za tři minuty.

**[Výsledky ostrého pilotu a meze ověření](docs/windows-pilot.md)** · [Výchozí stav a záloha](docs/pilot.md) · [Import OM](docs/import-classic.md) · [Pravidlo Exchange](docs/exchange.md) · [Nasazení doplňku a testovací matice](docs/outlook-addin.md)

**[Interní správa podpisů](https://outlook.hgmann.local/)** používá Microsoft Entra ID a účet `admin@hagemann.cz`. [Stav doplňku](https://outlook.hgmann.local/status) zůstává dostupný bez přihlášení. Viz [instalace a zabezpečení administrace](docs/admin.md) a [pilot na WIN-ABRA a TERMINAL2016](docs/windows-pilot.md).

Hostovaná administrace [synchronizuje členy skupiny Podpisy HAGEMANN](docs/admin.md#synchronizace-skupiny-a-aktivace) po 15 minutách. Přehled po minutě obnovuje poslední ověřená automatická a ruční spuštění doplňku. Členové bez zálohy jsou jen ke čtení.

Pro přímé členy skupiny **Podpisy HAGEMANN** je zapnutý [automatický import cloudových podpisů](docs/admin.md#cloudové-podpisy-v-outlooku). Při psaní zprávy doplněk předá ověřenou identitu Office. Služba načte obsah podpisů a obě výchozí volby přes experimentální rozhraní Outlook Cloud Settings. Potřebuje spojení s interním serverem a delegované `MailboxSettings.Read`. Přehled v administraci rozlišuje aktivitu doplňku, stav importu a verze pro odesílání. Uložené kopie zůstávají oddělené od schválených podpisů a kampaní.

Volitelná [skupinová správa PF 2027](docs/group-pf.md) přidává do hostované administrace porovnání podpisů, hromadné schválení, přípravu českých a slovenských kopií, přepnutí výchozích voleb a časovanou obnovu. Vyžaduje samostatnou konfiguraci obou služeb a [ověření výjimek Exchange](docs/exchange-group.md). Výchozí stav je vypnuto.

## Spuštění na místním počítači

Použijte Node.js podle `.nvmrc` (minimálně 22.18, méně než 27) a npm 10 nebo novější. V kořeni projektu spusťte následující příkazy.

```powershell
npm ci
npm run check
npm run build
npm start
```

Otevřete [administraci na 127.0.0.1:3000](http://127.0.0.1:3000/). Výchozí režim `demo` používá fiktivní adresy `example.test` a skupiny Obchod a Výroba. Skutečný účet je v ukázce zamčený. Ukázková databáze je trvalá a nevydává podpisy pro Outlook. Při vývoji lze místo sestaveného klienta spustit `npm run dev` a v druhém terminálu `npm run dev:client` s proxy na port 3000.

### Pilot bez aktivace PF

Po sestavení spusťte samostatně následující příkazy v PowerShellu. Na stejném portu nesmí současně běžet demo.

```powershell
$env:SIGNATURE_MODE = 'pilot'
$env:PF_EXCHANGE_CLEARED = 'false'
npm start
```

Místní pilot umožňuje pouze `ondrej.moravec@hagemann.cz`. Hostovaná správa navíc eviduje [ověřený prázdný podpis formulářů](docs/windows-pilot.md#zkouška-aktivace-pro-formuláře). Bez kompletní konfigurace Entra vrací místní rozhraní doplňku HTTP 204. Kontrola a náhled zůstávají dostupné. Změny prostředí lze také uložit do místního `.env` podle [vzoru](.env.example). Po změně restartujte server.

1. Porovnejte výchozí podpisy pro nové zprávy a odpovědi v používaných klientech. Před větší úpravou nejprve uložte výchozí verzi.
2. V administraci zvolte **Importovat**. Vložte obsah z editoru Outlooku nebo načtěte HTML. U místního souboru vyberte i jeho PNG, JPG či GIF. Odkazy na lokální obrázky se převedou na vložená data. Místní export OM lze zálohovat a jednou importovat také přes `npm run import:classic`. [Popis zálohy](docs/import-classic.md) uvádí omezení na konkrétní kódování i účet.
3. Zvolte zdroj, název a druhou variantu. Může být shodná, samostatná nebo vypnutá. Uložte, zkontrolujte náhled obou variant včetně odkazů a obrázků a potvrďte ověření. Přepínač náhledu s PF nic nenasazuje. Úpravy i kopie starších verzí vždy čekají na nové ověření.
4. S běžícím místním pilotem na portu 3000 spusťte v druhém terminálu `npm run pilot:rehearse`. Skript zkontroluje ověřený podpis na kopii v paměti před expirací a při ní. Používá simulovanou položku Office.js. Neodesílá e-mail a neposouvá systémový čas.
5. Pro skutečné nasazení postupujte podle [registrace a testů](docs/outlook-addin.md) a [oddělení od Exchange](docs/exchange.md). Pro další zaměstnance je schválena [distribuce bez změny podpisů](docs/windows-pilot.md#distribuce-doplňku-bez-změny-podpisů) a evidence spuštění. Skupiny pro kampaně jsou místní a členství ve skupině doplňku samo PF nezapíná.

## Kampaň a návrat

- **Přiřadit PF** připne zvolenou ověřenou verzi. Ve správě kampaně lze přiřadit nebo obnovit skupinu. Účty s chybějící či čekající aktuální zálohou se při přiřazení přeskočí. Návrat jednotlivce ani skupiny nemaže historii.
- PF je samostatný [animovaný GIF](https://hagemann.cz/pf/pf.gif) 600 × 240 bez textového odkazu. Platí pro interní i externí příjemce. Pro vypnutou variantu podpisu, prostý text nebo při chybě doplněk zachová chování klienta. Při výpadku proto může PF chybět.
- Každá žádost o podpis se vyhodnotí podle času serveru. Počínaje **10. 1. 2027 00:00 Europe/Prague** (`2027-01-09T23:00:00Z`) se PF nevydává, ani po odstávce. Uzavření se zapíše při prvním načtení. **Ukončit celou kampaň** je trvalé a působí ihned na další požadavky. Tyto změny samy nevypnou transportní pravidlo Exchange.
- Pokud se ověřená verze během kampaně změní, aplikace označí konflikt. Až do jeho vyřešení používá původní verzi, po konci vždy bez PF. Obnova skupiny konfliktní osobu přeskočí. Správce rozhodne, kterou ze zachovaných verzí ponechat. Souběžné zápisy ze starého přehledu končí HTTP 409. Změny v samotném Outlooku vyžadují nový import.
- Otevřené zprávy a uložené koncepty se zpětně nepřepisují. V historii konverzace mohou být dřívější PF. Při přepnutí účtu se podpis pro oprávněného odesílatele znovu nastaví jako celek. Doplněk nemá událost při odesílání.

## Data, oprávnění a konfigurace

Místní vývojový server na 127.0.0.1 nemá vlastní přihlášení. Jiný místní proces se k němu může připojit. Nevystavujte jej na sdíleném počítači, v síti ani přes proxy. Interní IIS předává výhradně vybrané cesty dvěma odděleným službám. Web správy má vlastní kontrolu identity v `apps/server/src/admin`. Doplněk má samostatnou registraci a přístup k databázi jen pro čtení. Nezapisujte do logů parametry URL, cookies ani tokeny.

Databáze `demo.sqlite` a `pilot.sqlite` a složka `originals` leží ve Windows v `%LOCALAPPDATA%\Hagemann\OutlookSignatureManager`. Mimo Windows služba standardně používá `~/.local/share/Hagemann/OutlookSignatureManager`. Úložiště není samostatně šifrované. Použijte soukromý profil, šifrovaný disk a řízenou zálohu mimo Git. Zálohujte databázi při zastavené službě spolu s původními soubory. SQLite blokuje přepis a smazání uložených verzí. SHA-256 váže obsah na konkrétní účet. Ověření a přiřazení jsou uložená samostatně. Správce disku má stále přístup k souborům.

Server uchovává přijaté HTML a zvlášť bezpečný náhled. Při importu přes formulář je vstupem HTML po vložení místních obrázků. Původní soubory proto uschovejte také. Vzdálené HTTPS obrázky zůstávají odkazy a mohou se změnit. Pro neměnnou kopii loga použijte vložený obrázek. SVG, chybějící soubory, nevyřešená CID, již obsažené PF a podpisy nad 30 000 znaků včetně PF nejsou určeny k nasazení. Před zobrazením se odstraní nepovolený obsah. Microsoft u [setSignatureAsync](https://learn.microsoft.com/en-us/javascript/api/outlook/office.body#outlook-office-body-setsignatureasync-member(1)) neuvádí podporu inline CSS. Vzhled je nutné zkontrolovat v cílových klientech.

| Proměnná | Význam |
| --- | --- |
| `PORT`, `LOG_LEVEL` | Místní port 3000 a úroveň logů info |
| `SIGNATURE_MODE` | `demo` nebo `pilot`, oddělená data |
| `ADDIN_ONLY` | Výchozí `false`. Při `true` musí být nastavený pilot a Entra. Server otevře existující pilotní databázi jen pro čtení a vypne administraci i na localhostu |
| `PF_EXCHANGE_CLEARED` | Výchozí `false`. Zapnout pouze po vyřešení překryvu. Server v pilotu při hodnotě `true` vyžaduje všechna tři ID |
| `ADDIN_ORIGIN` | HTTPS adresa doplňku bez koncového lomítka. Server neposkytuje TLS sám |
| `ADDIN_CLIENT_ID` | ID aplikace Entra při sestavení manifestu a ověřování tokenu |
| `ADDIN_TENANT_ID` | ID tenantu HAGEMANN |
| `ADDIN_PILOT_OID` | ID objektu konkrétního pilotního uživatele v tomto tenantu |
| `ADDIN_PROBE_OID` | ID objektu formulářů. V režimu `ADDIN_ONLY` umožní měřit spuštění pro tento účet. Samo o sobě nezapne PF. |
| `ADMIN_FORMS_PILOT` | Pouze hostovaná správa. Pro schválenou schránku formulářů po kontrole obou prázdných variant v Outlooku jednorázově uloží ověřený stav bez podpisu a zobrazí počty spuštění. Výchozí hodnota je `false`. |
| `PF_FORMS_EXCHANGE_CLEARED` | Nezávislé povolení samotného PF pro tuto schránku. Výchozí hodnota je `false`. Zapnout v obou službách až po ověření doplňku a vyloučení překryvu. Vyžaduje také přiřazení v kampani. |

ID zadávejte jako GUID malými písmeny. Server ověřuje [podpis a identitu v tokenu Entra](https://learn.microsoft.com/en-us/entra/identity-platform/claims-validation) včetně vydavatele, cíle, času, tenantu, objektu uživatele, klienta Office a rozsahu `access_as_user`. Adresa odesílatele musí navíc odpovídat pilotu. Graph, tajný klíč aplikace a oprávnění ke čtení všech schránek nejsou potřeba.

## Kód a rozhraní

- `apps/client/src` obsahuje administraci React a Tailwind. `apps/server/src/signatures` obsahuje úložiště, validaci HTML a ověřování Entra. `packages/shared/src/signatures.ts` definuje kontrakt a parametry PF.
- `apps/server/src/addin` obsahuje manifest a obsluhu událostí. `npm run build:addin` vygeneruje artefakty pod `apps/server/dist/public`. Výchozí ID a localhost slouží pouze ke kontrole sestavení.
- `GET /api/v1/signature?sender=...&mode=new|reply` přijímá Bearer token a vrací pouze `{html}` nebo 204. Ostatní trasy pod `/api/v1` jsou místní, používají hlavičku `X-Signature-Admin: 1` a JSON. Zápisy vyžadují poslední `revision` z `GET /dashboard`.
- `POST /accounts/:email/versions` přijímá název, zdroj, `newHtml` a `replyHtml`. Hodnota `null` vypíná danou variantu. Ověření používá `POST /accounts/:email/versions/:id/verify`. Obnova a přiřazení používají `POST /campaign/restore` a `POST /campaign/assign` s polem `email` nebo `group`. `POST /campaign/end` kampaň uzavře. `POST /accounts/:email/resolve` přijímá `keep` s hodnotou `baseline` nebo `current`.
- Přidaná knihovna `sanitize-html` s typy filtruje HTML a styly před zobrazením. `jose` ověřuje podepsané tokeny podle veřejných klíčů Microsoftu. `esbuild` je přímá vývojová závislost pro sestavení jednoho skriptu bez importů pro klasický Outlook. SQLite je součástí Node.js.
