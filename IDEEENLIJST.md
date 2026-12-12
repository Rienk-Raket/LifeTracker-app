# Ideeënlijst fase 3 (niet gebouwd, eerst bespreken)
- Rij verwijderen in de app.
- Vaste veldvolgorde of verborgen velden voor de check-in (afhankelijk van het definitieve datamodel).
- Herinnering/melding voor de dagelijkse check-in.
- Overzicht van trends in de app zelf.
- Waarschuwing als het geopende bestand ouder is dan de laatste export.
- slaap_uren automatisch voorstellen uit bedtijd en opstaantijd.
- Energie als batterij tonen (genoemd in kennisdocument 2.2).
- Snelle invoer voor week_log (week_id automatisch) en maand_log.
- Stappen en slaap importeren uit Apple Gezondheid (staat ook op de ideeënlijst van fase 1).
- Intake: alcoholdoel (stoppen/minderen/monitoren) vastleggen; het datamodel heeft er nog geen veld voor (open vraag 3).
- Intake: doelen (tbl_doel) en skills (tbl_skill) in de intake opnemen.

## Layout en interactie (eerst samen bespreken)
- Check-in als swipe-kaarten: één vraag per kaart, tik = volgende kaart.
- "Zelfde als gisteren": waarden van gisteren in één tik overnemen, daarna alleen afwijkingen aanpassen.
- Energie als batterij die je omhoog sleept; bedtijd/opstaantijd via een draaibare klok.
- Vloeiende schermovergangen met de View Transitions API (Safari 18+), tegel morpht naar formulier.
- Pijlerringen op het startscherm (vereist dat de app het scoremodel zelf berekent; nu doet Excel dat).
- Lang indrukken op een tegel voor snelle invoer (activiteit, transactie, journal).
- Afsluitanimatie bij een voltooide check-in, streak-teller.
