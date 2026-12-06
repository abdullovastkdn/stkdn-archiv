# Archív STKDN – portál

Statická stránka (GitHub Pages) nad SharePointom školy: https://stkdn.sharepoint.com/sites/ArchivSTKDN

* Prihlásenie školským účtom Microsoft 365 (@stkdn.sk) s overením MFA – žiadne vlastné heslá.
* Dokumenty zostávajú v SharePointe. Stránka ich iba číta cez Microsoft Graph s oprávneniami prihláseného používateľa:
  kto nemá prístup ku knižnici „Dôverné“, neuvidí ju ani tu.
* Funkcie: sekcie podľa registratúrneho plánu, prehliadanie priečinkov so stĺpcami (číslo spisu, dátum, osoba, rok vyradenia, originál),
  hľadanie aj v texte PDF, nedávne dokumenty, zoznam na vyradenie, otvorenie a stiahnutie.

## Nastavenie (raz)

1. **Microsoft Entra** (entra.microsoft.com) → Registrácie aplikácií → Nová registrácia
   * Názov: `Archív STKDN – portál`, iba účty v tomto adresári
   * Platforma **Jednostránková aplikácia (SPA)**, URI presmerovania: `https://abdullovastkdn.github.io/stkdn-archiv/redirect.html`
   * Povolenia API → Microsoft Graph → delegované: `User.Read`, `Sites.Read.All` → Udeliť súhlas správcu
2. Do `config.js` doplniť `clientId` (ID aplikácie) a `tenantId` (ID adresára).
3. Nahrať všetky súbory do repozitára GitHub a zapnúť Pages (Settings → Pages → branch main, / root).

Kým je `clientId` prázdne, stránka ukazuje iba ukážku s vymyslenými údajmi.

## Súbory
`index.html`, `app.js`, `app.css` – portál · `config.js` – nastavenia · `plan.js` – registratúrny plán ·
`demo.js` – ukážkové údaje · `redirect.html`, `redirect.js` – návrat z prihlásenia ·
`msal-browser.min.js`, `msal-redirect-bridge.min.js` – knižnica Microsoft MSAL 5.31.0 (licencia MIT, `MSAL-LICENSE.txt`).
