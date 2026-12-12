# Lifetracker webapp (fase 3, minimale versie) – 11-12-2026, gekoppeld aan lifetracker.xlsx schema_versie 1

## Wat de app doet
- **Eerste keer opstarten**: kies "Ik heb al een Lifetracker-bestand" of "Nieuw beginnen". Nieuw beginnen opent het lege sjabloon (`templates/lifetracker_leeg.xlsx`, gebouwd met het fase 2-bouwscript met `LEEG=1`: alle tabellen, dashboard en startinhoud, geen voorbeelddata) en loopt een intake van 6 stappen door:
  1. Over jou: startdatum_logboek, lengte_cm, geboortejaar, referentie_geslacht (zet ook zwaar_drinken_glazen op 6 of 4) → `tbl_instelling` (open vraag 2).
  2. Pijlers: aan/uit en gewicht → `tbl_pijler` (open vraag 1).
  3. Leefstijl: roken (fys_sigaretten), werk of studie (ont_werk_voldoening, ont_uwes3), journal (men_reflectie_dagen_pct) → `tbl_indicator.actief` (open vragen 3, 5, 9).
  4. Geld: buffer_doel_eur, rekeningen, optioneel spaardoelen → `tbl_instelling`, `tbl_rekening`, `tbl_spaardoel` (open vraag 8).
  5. Gewoontes → `tbl_gewoonte`.
  6. Eerste check-in, daarna exporteren naar Bestanden.
  De peildatum op het dashboard wordt leeggemaakt (= vandaag). Je kunt de intake onderbreken; de app gaat verder waar je was. Open vragen 4, 6, 7 en 10 hebben geen veld in het datamodel en worden niet gevraagd.
- **Excel openen**: je kiest je Lifetracker-.xlsx in Bestanden. Het bestand wordt alleen in de browseropslag van je iPhone bewaard (IndexedDB). Er wordt niets verstuurd.
- **Bewerken**: per Excel-tabel rijen bekijken, aanpassen en toevoegen. Kolomnamen, tabellen en invoerregels (keuzelijsten, min/max, datum, tijd) leest de app uit het bestand zelf.
- **Check-in vandaag**: één scherm met de velden van `tbl_dag_log` en daaronder een status per actieve gewoonte (`tbl_gewoonte.actief = ja`, opgeslagen in `tbl_gewoonte_log`). Datum staat op vandaag. Bestaat de rij van vandaag al, dan pas je die aan (ook de gewoontes). Schalen tot 11 waarden (1-10, 0-5) en ja/nee zijn tikknoppen, zodat je weinig hoeft te typen.
- **Automatisch volgens het datamodel**: `ingevoerd_op` krijgt datum en tijd van invoer; nieuwe ID's krijgen voorvoegsel + (hoogste nummer + 1) met 6 cijfers (bijv. `trx_000402`), je kunt ze nog aanpassen; unieke kolommen worden gecontroleerd; bij openen controleert de app `schema_versie` (verwacht: 1).
- **Exporteren**: deelscherm opent; kies "Bewaar in Bestanden". Excel herberekent alle formules bij het openen.

Wat blijft intact: dashboard, grafieken, opmaak, validatie en formules. De app wijzigt alleen de cellen die je invult. Formulekolommen zijn alleen-lezen ("berekend in Excel"); bij een nieuwe rij wordt de formule van de rij erboven meegekopieerd en groeien het tabelbereik, de validatie en de voorwaardelijke opmaak mee.

## Cockpit (vanaf 12-12-2026)
- **Startscherm**: zes pijlerringen rond de totaalscore van de huidige ISO-week, pijlertegels met dekking, knop Check-in, snelle invoer (activiteit, transactie, journal), reeks dagen op rij. Tik op een tegel voor de indicatoren van die pijler. Pijlers onder 60% dekking tellen niet mee en tonen een half doorzichtige *voorlopige* score.
- **Scores**: `js/score.js` rekent het scoremodel van het kennisdocument (hst 9) na zoals de calc-bladen in Excel. Getest op 12-12-2026: 13 weken voorbeelddata en een intake-bestand, 1.079 waarden, 0 verschillen met de herberekening in LibreOffice.
- **Check-in als kaarten**: één vraag per kaart (vraagtekst uit `tbl_indicator.vraag`), volgorde = kolommen van `tbl_dag_log`. Tik op een cijfer of ja/nee = volgende kaart; energie als batterij om te slepen; swipe rechts = volgende, links = terug; "Zelfde als gisteren"; "Overslaan" laat de cel leeg (= niet gemeten). Kolommen van een inactieve indicator (bijv. sigaretten als je niet rookt) worden overgeslagen. Laatste kaart: gewoontes.
- **Afronding**: ringen lopen naar de nieuwe stand, tijd van de check-in, verschil met gisteren, reeks en invulgraad 7 dagen, export.
- Overgangen via View Transitions (iOS 18+); met "Beperk beweging" aan staan animaties uit.

## Installeren op iPhone (statische hosting, alleen code)
iOS staat een installeerbare, offline werkende app alleen toe via https. Daarom gaat alleen de appcode online; je logboekdata nooit.

Voorbeeld met GitHub Pages (gratis):
1. Maak op github.com een nieuwe repository, bijv. `lifetracker-app`. Gratis Pages werkt alleen met een **openbare** repository; daar staat dan alleen deze code in, nooit je Excel.
2. Upload de inhoud van deze map (index.html, sw.js, manifest.webmanifest en de mappen css, js, vendor, icons, templates) via "Add file" > "Upload files".
3. Settings > Pages > Source: "Deploy from a branch", branch `main`, map `/ (root)` > Save. Na 1 à 2 minuten staat de app op `https://<gebruikersnaam>.github.io/lifetracker-app/`.
4. Open die link in **Safari** op je iPhone > deelknop > **Zet op beginscherm**.
5. Open de app vanaf het beginscherm, tik op "Excel openen" en kies je bestand.

Belangrijk:
- Data staat per app: de beginscherm-app en Safari hebben elk hun eigen opslag. Gebruik altijd de beginscherm-app.
- Exporteer regelmatig: verwijder je de app of wist iOS websitedata, dan is de lokale kopie weg. Je .xlsx in Bestanden is je back-up.
- Werk je ook op de laptop in Excel, open daarna in de app opnieuw het nieuwste bestand ("Ander bestand openen"), anders werk je met twee versies.

## Techniek
- Geen server, geen account, geen externe verzoeken (Content-Security-Policy staat alleen eigen bestanden toe).
- JSZip 3.10.1 (MIT) lokaal in `vendor/`.
- Vaste modelnamen staan in `js/model.js`; al het andere (kolommen, types, keuzelijsten, grenzen) leest de app uit het bestand.
- Getest (11-12-2026) in Chrome met iPhone 14-weergave op `lifetracker.xlsx`: check-in in `tbl_dag_log` + 5 gewoontes, nieuwe transactie met automatische ID, opnieuw openen van de check-in, herladen. Daarna in LibreOffice herberekend: tabellen correct uitgebreid, 0 nieuwe formulefouten in calc- en dashboardbladen. Nog niet getest op een echte iPhone en in Microsoft Excel.
