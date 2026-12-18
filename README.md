# AAP išdavimo žurnalas

Paprastas web puslapis sandėliui: subrangovų darbuotojams išduodamų asmeninių apsaugos priemonių (AAP) registravimas. Duomenys saugomi SharePoint sąrašuose, puslapis prie jų jungiasi per SharePoint REST API su prisijungusio vartotojo Microsoft 365 paskyra.

Galimybės:

- **Išdavimas**: pasirinkti darbuotoją, vienu kartu išduoti kelias AAP su kiekiais, matyti, kas jam anksčiau išduota.
- **Žurnalas**: filtrai pagal darbuotoją, skyrių, AAP ir laikotarpį, eksportas į CSV (atsidaro Excel). Išdavimų įrašų per puslapį ištrinti negalima.
- **Darbuotojai** ir **AAP**: naujų įrašų pridėjimas.
- **Mėgstamos AAP** (★): išdavimo skiltyje kortelėmis rodomos tik jos, kitos randamos paieškoje. Jei sąraše `AAP` yra Taip/Ne stulpelis `Megstama`, žvaigždutės bendros visiems; jei ne, saugomos tik toje naršyklėje.
- **Trynimas**: darbuotojai ir AAP pažymimi neaktyviais (Taip/Ne stulpelis `Aktyvus`, numatytoji reikšmė Taip), žurnalo istorija lieka.
- „Kas išdavė“ imama automatiškai iš SharePoint lauko „Sukūrė“ (prisijungusi paskyra).

Puslapis yra statinis (HTML + JS), serverio nereikia. Slaptažodžių ar raktų kode nėra.

## 1. SharePoint sąrašai

Sukurkite tris sąrašus pagal Excel šabloną `AAP_sarasu_sablonas.xlsx` (instrukcija jo pirmame lape):

| Sąrašas | Stulpeliai (vidiniai pavadinimai) |
|---|---|
| `Darbuotojai` | PilnasVardas, Vardas, Pavarde, Imone, Skyrius, Pareigos (tekstas), Aktyvus (Taip/Ne) |
| `AAP` | Pavadinimas (tekstas), Aktyvus (Taip/Ne), Megstama (Taip/Ne) |
| `Isdavimai` | Title (yra), Darbuotojas (peržvalga į Darbuotojai), AAP (peržvalga į AAP), IsdavimoData (data), Kiekis (skaičius) |

Puslapis stulpelius randa pagal vidinį arba rodomą pavadinimą, o `PilnasVardas` ir `Pavadinimas` gali būti ir sąrašo `Title` stulpelis.

## 2. Programėlės registracija Entra ID

Tai daro vartotojas su teise registruoti programėles (dažnai IT administratorius).

1. [Entra admin centras](https://entra.microsoft.com) → **Identity → Applications → App registrations → New registration**.
2. Name: `AAP zurnalas`. Supported account types: **Accounts in this organizational directory only**.
3. Redirect URI: platforma **Single-page application (SPA)**, adresas – tikslus puslapio adresas, pvz. `https://iremas-automation.github.io/aap-registracija/` (galima pridėti ir `http://localhost:8080/` bandymams).
4. Sukūrus nusikopijuokite **Application (client) ID** ir **Directory (tenant) ID**.
5. **API permissions → Add a permission → SharePoint → Delegated**: `AllSites.Write` (arba `AllSites.Manage`). Rekomenduojama paspausti **Grant admin consent**, kad vartotojų neklaustų sutikimo. Puslapis prašo `https://<tenant>.sharepoint.com/.default`, t.y. visų programėlei suteiktų SharePoint leidimų.

Puslapis veikia prisijungusio vartotojo teisėmis: sandėlio darbuotojai turi turėti redagavimo teises SharePoint svetainėje.

## 3. Nustatymai

`config.js`: `clientId`, `tenantId` ir `siteUrl` (svetainės adresas, pvz. `https://achemosgrupelt.sharepoint.com/sites/IremasSandelis`).

## 4. Paskelbimas

**GitHub Pages**: Settings → Pages → Source: *Deploy from a branch*, branch `main`, folder `/ (root)`. Nemokamame GitHub plane Pages veikia tik viešoms repozitorijoms; privačiai reikia GitHub Pro. Viešinti kodą saugu: jame nėra slaptų duomenų, o be įmonės Microsoft 365 paskyros duomenų niekas nepasieks.

Bandyti savo kompiuteryje: `python -m http.server 8080` repozitorijos aplanke ir atidaryti `http://localhost:8080/`.

## Failai

- `index.html`, `style.css`, `app.js` – puslapis
- `config.js` – aplinkos nustatymai
- `vendor/msal-browser.min.js` – Microsoft prisijungimo biblioteka (MSAL.js 3.30.0, MIT licencija)
