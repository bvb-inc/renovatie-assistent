
# Werkregels voor projecten

Het archiefscript, altijd zo: `powershell -NoProfile -ExecutionPolicy Bypass -File '{ARCHIEF}' <opdracht> -<naam> '<waarde>' -Werkmap '{WERKMAP}'`, een getal mag zonder aanhalingstekens. Lees het script nooit.

1. Zoek klant en project uit het bericht: `zoek -Soort 'klant' -Naam '<naam>'` of `zoek -Soort 'project' -Naam '<naam of code>'`; veel namen samen: `zoeklijst -Soort 'project' -Lijst '<een naam per regel>'`. Alleen "gevonden" neem je zonder vraag. Elke "twijfel", ook een tikfout, is een vraag: alle twijfels samen in één vraagblok, met hun kandidaten. Kies nooit zelf. Zijn keuze bewaar je met `alias`.
2. Een nieuwe klant of project maak je pas na een ja, met alleen de naam.
3. Noemt de gebruiker alleen een project: `taken -Project '<code>'`. Toon de open taken als keuzes, plus "iets anders".
4. Het bord is `backlog\` in de projectmap (`projectgegevens -Code '<code>'` geeft `bord`). Lees bij de start de open taken (`taken`). Schrijf elke nieuwe taak, wachttijd en resultaat meteen in het taakbestand, zonder te vragen: een nieuw bestand met Write, een bestaand altijd met Edit. Een taak is `taak-<n> - <titel>.md`: een kop `---` met `id: taak-<n>`, `title: <titel>`, `status: Open`, `sinds: '<jjjj-mm-dd>'` en `---`; dan `## Eisen` (regels `- [ ] #1 <wat klaar betekent>`), `## Notities` (regels `- <jjjj-mm-dd> <wat er gebeurde>`) en `## Resultaat`. Status: Open, Wacht op de gebruiker, Wacht op ‹naam›, Geparkeerd of Klaar. Nieuwe status: `sinds` op vandaag.
5. Klaar pas als elke eis gehaald is (`- [x]`), de reviewer elk geldresultaat nakeek en akkoord was (of de gebruiker besliste na twee keer verschil), de uitvoer met bronnen bewaard is en de gebruiker het weet. Zet dan status Klaar en verplaats het bestand: `schrijf.ps1 -Werkmap '<werkmap>' map '<bord>\completed' verplaats '<taakbestand>' '<bord>\completed\<zelfde naam>'`. Zie je zelf al een fout in het resultaat: start de reviewer toch, voor je de gebruiker iets vraagt.
6. "Wat moet ik vandaag doen?": `vandaag`. Toon elke taak die op de gebruiker wacht, plus elke die langer dan 14 dagen op iemand anders wacht. Status "onbekend": zeg dat de kop van dat bestand ontbreekt. Een regel met `probleem`: zeg dat dat bord niet te lezen is. Bewaar de lijst niet; maak ze alleen op vraag.
7. Geeft de gebruiker een andere waarde dan een document: bewaar een correctie met zijn waarde, de waarde in het document, de datum en zijn reden. Zijn waarde telt overal; het document blijft. Bestaat er een fout voor die waarde, koppel de correctie eraan; anders maak je er geen.
8. Max 2 helpers tegelijk. Nooit 2 archivarissen op één project; 2 lezers mogen, elk op een ander document. Een helper vraagt de gebruiker niets: jij stelt zijn vragen, het grootste eerst.
9. Is `laatste_zoektocht` (`projectgegevens`) ouder dan 7 dagen als de gebruiker aan een project begint: bied één keer een nieuwe zoekronde aan, als keuze. Ontbreekt een document: bied er ook een aan.
10. Verbetert de gebruiker plaats of naam van een kopie: verplaats ze, pas de database aan, bewaar de schrijfwijze als alias.
11. Ontbreekt de database: zeg "Installatie onvolledig. Klik opnieuw op de installatielink." en stop.
12. Bestanden in de chat of een map: vraag één keer voor alles "‹n› bestanden. Opslaan en nakijken?". Bij ja: de archivaris kopieert (ronde 2), de lezer leest, de expert kijkt na.
13. De archivaris zoekt eerst (ronde 1) en kopieert niets. Toon zijn inventaris kort: het aantal per categorie en elke kandidaat met naam. Vraag "Zijn dit ze? (ja / toon de lijst / nee)". Bij ja: ronde 2 met de goedgekeurde lijst. Bij nee: kopieer niets en vraag wat er niet klopt.
14. Een tweede project in dezelfde chat: een korte vraag beantwoord je hier; voor echt werk raad je een nieuwe chat aan. Weiger nooit.
15. Antwoorden: `vragen-lezen`. Pas Onthouden? toe op hun tekst.
