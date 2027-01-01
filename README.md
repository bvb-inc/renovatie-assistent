# renovatie-assistent

Werkregels en bewaking voor een renovatie-assistent in Claude (Claude Code-plugins).

- `assistent-basis`: werkregels bij de start, bewaking en een proefrit. De bewaking laat alleen PowerShell-opdrachten van een veilige lijst door (lezen, zoeken, Excel en Word lezen) en alleen lees-acties in Outlook. Al het andere vraagt eerst: verwijderen, verplaatsen, kopiëren, andere programma's en elke Bash-opdracht.
- `assistent-expertise`: documenten per project, nakijken en de database (vraagt `assistent-basis`).
- `install.ps1` zet de catalogus en beide modules klaar voor één werkmap, zonder keuze. Het haalt de officiële `sqlite3.exe` (gecontroleerd op vingerafdruk, in `.claude` van de werkmap) en maakt een lege database. Een tweede keer herstelt en zegt wat het deed; het eindigt met een zelftest. Het schrijft geen toelatingsregels: de bewaking van het pakket laat veilige acties zelf door. Het verwijderscript zit in het pakket: zonder `-Ja` toont het alleen wat weggaat en wat blijft. De installatie zet een reservebewaking in de werkmap: staat het pakket uit of ontbreekt het, dan vraagt die vóór elke PowerShell-opdracht en elke bewerking.
- `docs\index.html`: de installatiepagina. Ze opent de Claude-app met het installatieverzoek, laadt niets van buiten en zet geen cookies.
- `scripts\lees.ps1` zet een Excel- (.xlsx) of Word-bestand (.docx) om in tekst, zonder Excel, Word of Python. Het leest alleen.
- Tests: `tests\test-guard.ps1`, `tests\test-start.ps1`, `tests\test-lees.ps1`, `tests\test-install.ps1`, `tests\test-install-expertise.ps1`, `tests\test-reserve.ps1`, `tests\test-page.ps1`, `tests\test-assistent.ps1`, `tests\test-controles.ps1`, `tests\test-namen.ps1`, `tests\test-rekenen.ps1`, `tests\test-excel.ps1`, `tests\test-fouten.ps1`, `tests\test-facturen.ps1`, `tests\test-onderhoud.ps1` (Windows PowerShell 5.1).

Bevat geen klantgegevens.
