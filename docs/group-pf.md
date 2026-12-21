# PF 2027 v Outlooku pro skupinu Podpisy HAGEMANN

Jde o volitelný režim hostované administrace. Zápis do Outlook Cloud Settings je experimentální. Lokální testy simulují tuto službu, přihlášení i Exchange. Schválení návrhu a instalace kódu samy žádnou schránku nepřepnou.

## Nastavení před prvním použitím

- Zachovejte [stávající import](admin.md#cloudové-podpisy-v-outlooku), aktualizujte obě služby ze stejné verze a zálohujte provozní data mimo Git. Zápis povolte až po schválení provozního přístupu. Místní ukázka na localhostu do Microsoft 365 nezapisuje.
- Na obou službách je nutné `ROAMING_GROUP_ENABLED=true`, `ROAMING_GROUP_PF_ENABLED=true`, `ADDIN_PILOT_OID` a `ROAMING_GROUP_SK_OID`. Poslední hodnotu vyplňte aktuálním ID objektu Entra pro `michal.casnocha@hagemann.sk`. Ověřte ho nezávisle proti přímému členství. Nesoulad adresy a ID přepnutí zablokuje. ID, přístupové údaje a obsah podpisů nepatří do repozitáře.
- V `SIGNATURE_DIRECTORY` zapisuje jediná instance administrace soubor `group-pf-2027.json` s rozhodnutími a otisky verzí. Služba doplňku má k němu pouze čtení. V `ROAMING_DIRECTORY` zapisuje jediná instance služby doplňku stavové soubory `pf-<uuid>.json` a archiv `roaming.sqlite`. Administrace má pouze čtení. Cesty musí být absolutní a mimo repozitář. Povolte přístup pouze potřebným službám a správcům.
- Na službě doplňku nastavte `ROAMING_GROUP_EXCHANGE_DIRECTORY` podle [návodu k výjimkám](exchange-group.md). Samostatná úloha musí pracovat v připojené relaci Exchange a pravidelně obnovovat potvrzení. Web ani doplněk nepotřebují oprávnění ke správě pravidel. Bez ověření se výchozí podpis nepřepne. Úloha nemění datum ukončení pravidla. Před nasazením zvlášť ověřte jeho konec a účinek ve skutečně doručené zprávě.
- Pro každou výslovně schválenou schránku je potřeba delegovaný souhlas Exchange Online pro `MailboxSettings.ReadWrite` a obnovitelný přístup `offline_access`. Souhlas typu `Principal` omezte na konkrétní identitu. Oprávnění zahrnuje i další nastavení schránky. Schválení v administraci samo souhlas v Entra nevytvoří. Nepoužívejte hesla zaměstnanců.
- První automatické spuštění doplňku ve firemní síti nebo přes VPN předá ověřenou identitu Office. Pracovní služba před prvním zápisem ověří zašifrování, dešifrování a obnovu tokenu. Token váže na identitu a úlohu, používá stávající klíč `ROAMING_KEY_PATH` a certifikát `ROAMING_CERT_PATH`. Privátní klíč má jen služba doplňku. Při výměně klíče zajistěte nové připojení dříve, než ztratíte možnost obnovy. Provozní data a zálohy chraňte jako přihlašovací údaje.
- Zkontrolujte, že běžící pilot Lucie a původní režim Formulářů zůstaly při aktualizaci zachovány. Skupinová správa jejich nastavení nepřebírá. Dosavadní oprávnění Lucie má vlastní časové omezení.

## Postup správce

1. V [administraci](https://outlook.hgmann.local/) otevřete **PF 2027 v Outlooku**. V náhledu porovnejte původní a výslednou podobu obou voleb. Neaktivní podpisy se do kampaně nekopírují. Vypnutá volba zůstává vypnutá. U dvou vypnutých voleb se aktivace zastaví.
2. U jedné nebo více schránek potvrďte **Ověřit zálohy** a zvlášť **Povolit přístup**. Pro změněný originál znovu otevřete náhled. Pokud už běží schválená skupinová kampaň, splnění poslední podmínky zařadí schránku automaticky.
3. **Vytvořit kopie** připraví podpisy v Outlooku se zachováním původních voleb. Při shodných volbách stačí jedna kopie. Originály včetně RTF zůstávají nedotčené. Kopie obsahuje HTML s jedním GIFem a původní prostý text. Obrázek se v prostém textu neobjeví. RTF se znovu negeneruje. Náhled zobrazí jen vložené podporované obrázky a přesné adresy [českého](https://hagemann.cz/pf/pf.gif) nebo [slovenského](https://hagemann.cz/pf/sk.gif) PF.
4. **Nastavit PF jako výchozí** přepne vybranou dávku po ověření kopií, přístupu a výjimky Exchange. **Schválit skupinovou kampaň** zahrne automaticky i budoucí přímé členy po splnění stejných podmínek. Během šíření výjimky nebo na klientech bez roamingového podpisu může PF chybět.
5. U Ondřeje vždy samostatně připravte kopii **OM PF 2027**, znovu otevřete náhled zpětně načtené kopie a teprve poté spusťte přepnutí. Původní OM, PF26 a historie verze 3 zůstávají. Po převodu doplněk už nevydává verzi 3 ani po skončení kampaně.
6. Zkontrolujte stav v administraci a zvlášť nový e-mail, odpověď, přeposlání, návrat do konceptu a přepnutí účtu ve skutečném Outlooku. Odeslání kontrolní pošty vyžaduje schváleného příjemce. Stav aktivní znamená potvrzení nastavení zpětným čtením. Synchronizace otevřených klientů a způsob zobrazení na telefonu se mohou lišit.

V náhledu archivu se vložené obrázky `data:image/jpg;base64,…` zobrazují jako `image/jpeg` bez mezer a zalomení v datech. Původní HTML, kopie v Outlooku i pravidla publikace zůstávají beze změny.

### Porovnání loga a samostatná výměna před kampaní

V chráněném adresáři `SIGNATURE_DIRECTORY` mimo Git může správce připravit soubor `logo-draft-<digest>.json` pro konkrétní otisk zálohy dané schránky. U JPEG se ukládá `jpegSha256`, u PNG `sourcePngSha256` (SHA-256 bajtů starého loga malými hexadecimálními číslicemi). Druhým polem je `pngBase64` (ověřené průhledné PNG do 512 KiB v Base64 bez předpony a mezer). U výměny PNG musí mít náhrada odlišný otisk a skutečně průhledné pixely. Při změně verze zálohy se návrh nepřenáší.

V **Kontrole podpisů** zvolte **Návrh s průhledným logem**. Administrace nahradí v náhledu HTML pouze odpovídající vložený JPEG nebo PNG. Pokud má původní obrázek šířku i výšku, ponechá oba rozměry. U PNG bez obou údajů se uplatní vlastní rozměry nového obrázku. Barevné pozadí slouží ke kontrole průhlednosti. V tomto režimu nelze schválit kampaň. Volba **PF 2027** vždy ukazuje skutečnou zálohu a plán kampaně bez této náhrady. Návrh neaktualizuje originál, RTF, zálohu ani kopii s PF v Outlooku.

Trvalou změnu provádějte jen po samostatném schválení konkrétního návrhu. Podporované jsou shodné zapnuté volby, jeden vložený JPEG nebo PNG a případně stejný obrázek ve VML. Nová kopie s příponou ` PNG` obsahuje HTML s jedním PNG a původní prostý text. V HTML zůstávají podporované odkazy a formátování náhledu včetně nulových okrajů z Wordu. Původní dokument Word včetně RTF zůstává u původního názvu. Při neshodě úlohu zastavte a prověřte stav v Outlooku.

1. Připojte schránku před ověřením zálohy pro PF. U dané úlohy musí být schválený přístup, `intent=none` a skupinová kampaň vypnutá. Přeneste do chráněného adresáře pouze ověřený návrh. Pomocí `logoPlan` porovnejte výstup s odsouhlaseným náhledem a zkontrolujte i shodu odkazů, rozměrů a textu.
2. Správce mimo web vystaví v `SIGNATURE_DIRECTORY` časově omezený soubor `logo-approval-<id>.json`. Obsahuje přesné `id`, `oid`, `email`, `baseline` z úlohy, zkontrolovaný otisk celého plánu `target` z `logoPlan` a mez platnosti `until` v milisekundách od epochy UTC. Přístup k zápisu do adresáře je oprávněním ke správě podpisů. Soubor neschvaluje PF.
3. Pracovní služba ověří totožnost i nezměněný originál, vytvoří kopii, přečte ji z Outlooku a přepne obě volby. Po ověření zápisu uloží do `logo.installed` otisk skutečného výsledku. Zkontrolujte novou zálohu a teprve nad ní ověřte a spusťte PF. Při expiraci nebo vypnutí PF služba obnoví výchozí volby z nové zálohy s PNG. K obnově nepotřebuje soubory návrhu ani schválení loga.

Pokud se první ověření uložené kopie s PNG nezdaří, služba během platnosti schválení po pěti minutách nebo při dalším spuštění doplňku znovu zkontroluje obsah. Bere v úvahu kódování pevných mezer, zalomení textu z Wordu a mezery ve stylech přidané Outlookem. Kontrola je pouze pro čtení. Chybějící kopii znovu nevytvoří. K přepnutí v dalším průchodu musí souhlasit schválená kopie, původní podpisy i obě výchozí volby.

Při zpětném čtení kopie s PF může Outlook společně přidat předponu `x_` k identifikátoru obrázku z Wordu (česky `x_x_obrázek_x0020_1` nebo slovensky `x_x_x_Obrázok_x0020_112233`) a třídám `spanWithBackgroundColor` a `OWAAutoLink`. Služba přijímá právě jednu přidanou předponu u jedinečného identifikátoru bez dalších odkazů a bez připojených stylů. Změny samotného obrázku, jeho rozměrů, textu nebo cíle odkazu dál znamenají konflikt.

U kopie s PF může Outlook také odstranit jednu běžnou mezeru za dvěma pevnými mezerami u popisku `Email:` před podtrženým odkazem `mailto:`. Obě pevné mezery i celý odkaz musí zůstat. Kontrola nepřijme tuto odchylku v předformátovaném textu ani u originálu.

## Obnova a řešení chyb

Pokud se uložená kopie liší od návrhu, služba ji znovu načte při dalším spuštění doplňku nebo po pěti minutách. To platí pro samostatnou přípravu kopie a pro individuálně schválené spuštění. Obě výchozí volby, původní podpisy včetně RTF i všechny očekávané kopie musí odpovídat schválené verzi.

V HTML kopie může Outlook přidat předponu `x_` ke třídě odkazu `OWAAutoLink` nebo jednu další předponu `x_` k jedinečnému identifikátoru `x_Signature` u prvku `div`, na který nevede odkaz. Samotná kontrola nezapisuje do Outlooku ani Exchange. Po úspěšné kontrole individuálně schválené kopie ověří služba při dalším průchodu výjimku Exchange. Pilot OM stále vyžaduje samostatné schválení po přípravě kopie.

Každý průchod služba zahájí při startu nebo po dokončení předchozího průchodu s odstupem nejvýše 15 sekund. Od **10. 1. 2027 00:00 v Praze** (`2027-01-09T23:00:00Z`) neaktivuje další kopie a obnovuje obě původní volby. Na dobu zápisu má vliv dostupnost Microsoftu. Po restartu služba přečte skutečný stav. Otevřené koncepty se neupravují. Případná chyba neblokuje odeslání.

- **Vypnout PF** vyřadí schránku z automatického opakování. **Ukončit skupinovou kampaň** zastaví celé skupinové nasazení. Původní samostatné piloty se tím neukončí. Ukončení celé původní kampaně v administraci ukončí i skupinovou. Po ručním vypnutí se výjimky ponechají do termínu PF. U schránek mimo řízené nasazení může nadále působit původní pravidlo Exchange.
- Při potvrzeném odchodu ze skupiny se vrátí původní volby, požádá se o vrácení původního stavu pravidla a schránka se odpojí. Výpadek synchronizace zastaví přidávání, nevyvolá odchod. Při opětovném přidělení stejné adresy jiné identitě je nutná kontrola správce.
- Při konfliktu se žádná cizí změna nepřepíše. Porovnejte obě volby a obsah se zálohou. Po ověřené ruční obnově se opakovaným čtením potvrdí výsledek, pokud se obsah podpisů shoduje. Jinak zůstane upozornění k dořešení. Při výpadku služby nedokončené úlohy nemažte.
- U schválených schránek připojení přetrvává mezi kampaněmi. **Odpojit** nejdřív zajistí návrat podpisu a potom odstraní uložený obnovovací token. Při odvolání oprávnění před obnovou je třeba ověřit návrat ručně. Osobní souhlas v Entra odvolejte zvlášť, bez změny organizačního čtení.
- Nevypínejte službu, příznak skupinové správy ani plánovanou kontrolu Exchange, dokud zbývají otevřené obnovy nebo vracení výjimek. Změny pravidla třetí stranou vyžadují kontrolu podle [návodu Exchange](exchange-group.md).
