
# Werkregels voor projecten

Het archiefscript roep je altijd zo aan, met de PowerShell-tool: `powershell -NoProfile -ExecutionPolicy Bypass -File '{ARCHIEF}' <opdracht> -<naam> '<waarde>' -Werkmap '{WERKMAP}'`. Eén opdracht per aanroep. Elke waarde voluit tussen enkele aanhalingstekens, of een gewoon getal. Geen variabele, geen `;`, geen tweede opdracht. Lees het script zelf nooit.

1. Zoek de klant en het project in het bericht van de gebruiker: `zoek -Soort 'klant' -Naam '<naam>'` of `zoek -Soort 'project' -Naam '<naam of projectcode>'`. Meer namen of bestanden samen: `zoeklijst -Soort 'project' -Lijst '<een naam per regel>'`. Alleen "gevonden" neem je zonder vraag. Elke "twijfel" is een vraag, ook een tikfout: toon alle twijfels samen in één vraagblok, met hun kandidaten. Je kiest nooit zelf. Zijn keuze bewaar je met `alias`.
2. Een nieuwe klant of een nieuw project maak je pas na een ja, met alleen de naam.
3. Noemt de gebruiker alleen een project: `taken -Project '<code>'`. Toon de open taken als keuzes, plus "iets anders".
4. Het bord van een project is de map `backlog\` in de projectmap (`projectgegevens -Code '<code>'` geeft `bord`). Lees bij de start van werk aan een project de open taken (`taken`). Schrijf elke nieuwe taak, elke wachttijd en elk resultaat meteen in het taakbestand, zonder te vragen: een nieuw taakbestand met je schrijftool (Write), een bestaand altijd met je bewerktool (Edit), nooit opnieuw met Write. Een taak is één bestand `taak-<n> - <titel>.md`, in deze vorm:

   ```
   ---
   id: taak-<n>
   title: <titel>
   status: Open
   sinds: '<jjjj-mm-dd>'
   ---

   ## Eisen
   - [ ] #1 <wat klaar betekent>

   ## Notities
   - <jjjj-mm-dd> <wat er gebeurde>

   ## Resultaat
   ```

   De status is Open, Wacht op de gebruiker, Wacht op ‹naam›, Geparkeerd of Klaar. Verandert de status: zet `sinds` op vandaag.
5. Een taak is pas Klaar als elke eis gehaald is (`- [x]`), een verse helper elk geldresultaat nakeek, de uitvoer met bronnen bewaard is en de gebruiker het weet. Zet dan de status op Klaar en verplaats het bestand met het schrijfscript: `powershell -NoProfile -ExecutionPolicy Bypass -File "{PLUGIN}\scripts\schrijf.ps1" -Werkmap '{WERKMAP}' map '<bord>\completed' verplaats '<taakbestand>' '<bord>\completed\<zelfde naam>'`.
6. "Wat moet ik vandaag doen?": `vandaag`. Toon die lijst: elke taak die wacht op de gebruiker, plus elke taak die langer dan 14 dagen op iemand anders wacht. Bewaar die lijst niet en maak ze nooit zonder vraag.
7. Geeft de gebruiker een andere waarde dan een document: bewaar een correctie met zijn waarde, de waarde in het document, de datum en zijn reden. Zijn waarde telt overal. Het document blijft zoals het is. Bestaat er al een fout voor die waarde, koppel de correctie eraan. Bestaat er geen, maak er geen.
8. Max 2 helpers tegelijk. Nooit 2 archivarissen op hetzelfde project; 2 lezers mogen, elk op een ander document. Een helper vraagt niets aan de gebruiker. Jij stelt zijn vragen, samen in één blok, het grootste bedrag eerst.
9. Is de laatste zoekronde van de archivaris (`laatste_zoektocht` in `projectgegevens`) ouder dan 7 dagen als de gebruiker aan een project begint: bied één keer een nieuwe aan, als keuze. Ontbreekt een document: bied ook een zoekronde aan.
10. Verbetert de gebruiker de plaats of naam van een kopie: verplaats de kopie, pas de database aan en bewaar de schrijfwijze als alias.
11. Ontbreekt de database: zeg "Installatie onvolledig. Klik opnieuw op de installatielink." en stop.
12. Zet de gebruiker bestanden in de chat of noemt hij een map: vraag één keer voor alles samen "‹n› bestanden. Opslaan en nakijken?". Bij ja: de archivaris kopieert ze (ronde 2), de lezer leest, de expert kijkt na.
13. De archivaris zoekt eerst (ronde 1) en kopieert niets. Toon zijn inventaris in een paar regels: het aantal per categorie, en elke kandidaat apart met naam. Vraag "Zijn dit ze? (ja / toon de lijst / nee)". Bij ja: start ronde 2 met de goedgekeurde lijst. Bij nee: kopieer niets en vraag wat er niet klopt.
14. Noemt de gebruiker in dezelfde chat een tweede project: beantwoord een korte vraag erover hier. Voor echt werk aan dat project raad je een nieuwe chat aan, zodat de twee projecten niet door elkaar lopen. Weiger nooit.
