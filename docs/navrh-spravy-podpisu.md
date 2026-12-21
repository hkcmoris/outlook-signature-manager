# Návrh skupinové správy roamingových podpisů

Schválený návrh ze 17. 12. 2026. Pro PF 2027 platí [postup skupinové správy](group-pf.md). Dosavadní stav pilotu dokládají [záznamy z ověření](windows-pilot.md). Jednotná šablona patří do další etapy.

## PF 2027 nad současnými podpisy

Správce uvidí v administraci u každého přímého člena skupiny Podpisy HAGEMANN stav připojení, poslední načtení, obě výchozí volby, ověření zálohy, stav výjimky Exchange a výsledek kampaně. Samotné spuštění doplňku nedokládá úspěšný import. U čekající schránky musí být zřejmé, co chybí a zda je potřeba zásah správce nebo zaměstnance.

1. **Připravit náhledy.** Uchovat neměnnou zálohu originálů a obou voleb pro konkrétní identitu. Ukázat původní a výslednou podobu vedle sebe. Při změně originálu vyžádat novou kontrolu.
2. **Schválit.** Správce může vybrat jednu nebo více schránek. Schválení dlouhodobého připojení schránky, ověření konkrétní zálohy a souhlas se spuštěním kampaně jsou samostatná rozhodnutí. Schválená skupinová kampaň zahrne i později přidané členy, jakmile splní stejné podmínky.
3. **Vytvořit kopie.** U každého používaného výchozího podpisu vytvořit kopii s jediným obrázkem [PF 2027](https://hagemann.cz/pf/pf.gif) o rozměru 600 × 240 px pod podpisem bez dalšího odkazu. Platí pro interní i externí příjemce. Po uložení znovu načíst obsah a ověřit, že původní podpisy a volby zůstaly zachované.
4. **Přepnout.** Ověřit možnost obnovy i při zavřeném Outlooku. Zajistit [výjimku Exchange](adr/0002-vyjimky-exchange-pro-pripravene-schranky.md) jen tam, kde je potřebná. Ověřit, že doplněk nebude vkládat další podpis. Těsně před přepnutím znovu ověřit členství, termín, verzi a obě volby. Po zápisu je znovu načíst z Outlooku.
5. **Obnovit.** Dne 10. 1. 2027 v 00:00 v Praze (`2027-01-09T23:00:00Z`) nebo při ručním ukončení vrátit obě volby a ověřit je čtením. Kopie zůstanou v nabídce Outlooku jako neaktivní. Nová kampaň vychází vždy z ověřeného osobního podpisu.

| Původní nastavení | Během PF 2027 |
| --- | --- |
| Obě volby používají stejný podpis | Jedna kopie s PF pro obě volby |
| Dva různé podpisy | Dvě samostatné kopie s PF |
| Jedna volba vypnutá | Kopie jen pro používanou volbu, druhá zůstane vypnutá |
| Obě volby vypnuté | Bez automatického přepnutí nebo změny Exchange, zobrazit ke kontrole |
| Schází ověření, podpis již obsahuje PF nebo nelze zachovat formát | Zastavit před přepnutím a zobrazit důvod |

### Přechod stávajících účtů

- **Ondřej** přejde až po samostatné kontrole obou náhledů. Použije se původní OM s PF a po kampani se vrátí OM. PF26 a schválená verze 3 zůstanou nedotčené. Je nutné ověřit zachování RTF a zastavit vkládání verze 3 doplňkem i po skončení PF.
- **Lucie** dokončí stávající pilot s vlastní obnovou na MTZ podpis. Skupinová kampaň ji podruhé nepřepne ani automaticky neprodlouží její dočasný přístup.
- **Formuláře** zůstanou ve zvláštním režimu doplňku.
- **Michal Časnocha** má již připravené [slovenské PF](https://hagemann.cz/pf/sk.gif). Po splnění běžných podmínek se použije přímo tato varianta.

### Ukončení a poruchy

| Situace | Výsledek |
| --- | --- |
| Správce vypne PF jednotlivci nebo skupině | Zastavit opětovné zařazení do této kampaně. Obnovit podpisy a zachovat ochranu před přidáním PF pravidlem Exchange do jeho konce. |
| Potvrzený odchod ze skupiny | Zastavit další nasazování, ihned zahájit obnovu a po jejím ověření vrátit původní stav Exchange a odpojit účet. Pokud pravidlo dál platí, může při odeslání přidat PF. |
| Výpadek synchronizace skupiny | Pozastavit nové aktivace. Výpadek sám o sobě neznamená odchod. Zachovat evidenci všech dosud neobnovených účtů. |
| Výpadek při zápisu nebo restart | Před opakováním znovu načíst skutečné volby a obsah. Včas zrušit rozpracované aktivace po termínu a dokončit obnovy. Odeslání e-mailu nesmí záviset na dostupnosti služby. |
| Souběžná změna v Outlooku | Zobrazit konflikt a ponechat ruční změnu do rozhodnutí správce. |
| Ztráta oprávnění | Zobrazit potřebu opětovného připojení a případnou nedokončenou obnovu i u bývalého člena. Úspěch lze potvrdit až po přečtení výsledku. |

[Připojení mezi kampaněmi](adr/0001-pristup-ke-schrankam-mezi-kampanemi.md) se týká jen schválených schránek. Schválení návrhu samo o sobě neuděluje oprávnění v Microsoft 365. Při přechodu může PF krátce chybět. Klient bez roamingového podpisu nemusí PF po zavedení výjimky zobrazit ani odeslat. Již rozepsané zprávy se při obnově hromadně nepřepisují.

## Budoucí jednotná šablona

Jméno a e-mail se převezmou z Entra ID. Správce zkontroluje údaje předvyplněné z ověřeného podpisu a může upravit pozici, pobočku, kontakty, osobní rozloučení a jazyk kampaně.

Šablona v pořadí podle předlohy obsahuje rozloučení, jméno a příjmení, pozici, firemní logo, adresu pobočky, mobil, pevnou linku a e-mail. Chybějící telefon nezanechá prázdný řádek. Plná šablona je společná pro nové zprávy i odpovědi. Krátké a vypnuté varianty zůstanou do kontroly zachované.

Editor nabídne text, obrázek nebo obojí nad rozloučením, pod logem nebo pod kontakty. Před spuštěním zobrazí překryvy s jinými kampaněmi. Každá schránka může mít současně jen jeden aktivní blok. Schválená změna profilu se během kampaně promítne do osobního i kampaňového podpisu. Po skončení zůstane poslední schválený osobní podpis.

## Co ověřit před rozšířením

- Simulovat termín obnovy, předčasné ukončení, odchod člena, nedostupnost služeb, změnu originálu, opakování požadavku a restart mezi zápisem a potvrzením.
- Na samostatně schváleném účtu ověřit novou zprávu, odpověď, přeposlání, návrat do konceptu, přepnutí odesílatele a návrat po kampani. Doručenou kopii a Odeslanou poštu ověřovat pouze u povolených testovacích zpráv.
- U každého klienta zaznamenat zvlášť skutečný výsledek v Outlooku a výsledek čtení v administraci. Zvlášť prověřit použití mimo firemní síť a na telefonu.
