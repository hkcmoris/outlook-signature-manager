# Jednorázový import pilotního podpisu OM

Tento postup je určen pouze pro místní profil Windows se schránkou `ondrej.moravec@hagemann.cz`. Před spuštěním zkontrolujte, že klasický Outlook používá **OM** pro nové zprávy i odpovědi a přeposílání a že export HTML odpovídá oběma variantám. Pokud se liší, použijte formulář pro import v administraci.

1. Spusťte místní server v režimu `pilot` na `127.0.0.1:3000`. Zkontrolujte, že jde o vaši instanci aplikace. Během kopírování podpis v Outlooku neupravujte.
2. Pod stejným uživatelem Windows spusťte v kořeni projektu `npm run import:classic`. Skript nemění nastavení Outlooku ani soubory v jeho profilu. Odmítne demonstrační režim. Pokud již účet obsahuje verzi ze zdroje `classic`, skončí bez dalších změn.
3. V administraci obnovte přehled a porovnejte obě varianty bez PF se skutečnými zprávami. Zkontrolujte diakritiku, logo, odkazy a umístění podpisu nad citovanou částí odpovědi. Ověření proveďte až po kontrole obou variant. Skript sám podpis neschvaluje a PF nepřiřazuje.

## Co se kam kopíruje

Zdrojová složka je `%APPDATA%\Microsoft\Signatures`. Skript načte pouze podpis `OM (ondrej.moravec@hagemann.cz)`. Uloží přesnou binární kopii souboru `.htm` a dostupných souborů `.txt`, `.rtf` a obsahu složky `_soubory`. Cesty se symbolickými odkazy a spojovacími body odmítá.

Každá záloha má vlastní časově označenou složku v `%LOCALAPPDATA%\Hagemann\OutlookSignatureManager\originals`. Až po zkopírování souborů vznikne `manifest.json` s účtem, časem UTC, relativními cestami, počty bajtů a SHA-256. Neúplnou složku bez manifestu nepoužívejte k obnově. Otisky souborů lze porovnat přes `Get-FileHash -Algorithm SHA256`. Přístup k zálohám omezte pomocí oprávnění Windows. Celou složku včetně manifestu udržujte mimo Git.

Pro tento konkrétní export skript dekóduje HTML jako Windows-1250. Obsahuje už vložené logo PNG v Base64. Do místní služby odešle toto HTML jako novou verzi ke kontrole pro obě varianty. Ostatní soubory zůstanou v záloze. Při chybě zápisu do služby zkontrolujte přehled před dalším spuštěním. Původní záloha se nepřepíše. Tento postup nezjišťuje změny cloudového podpisu a nenahrazuje kontrolu přímo v Outlooku.
