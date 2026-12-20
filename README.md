# renovatie-assistent

Werkregels en bewaking voor een renovatie-assistent in Claude (Claude Code-plugins).

- `assistent-basis`: werkregels bij de start, bewaking en een proefrit. De bewaking laat alleen PowerShell-opdrachten van een veilige lijst door (lezen, zoeken, Excel en Word lezen) en alleen lees-acties in Outlook. Al het andere vraagt eerst: verwijderen, verplaatsen, kopiëren, andere programma's en elke Bash-opdracht.
- `install.ps1` zet de catalogus en het pakket klaar voor één werkmap; het verwijderscript zit in het pakket. Naast de twee toelatingsregels zet de installatie een reservebewaking in de werkmap: staat het pakket uit of ontbreekt het, dan vraagt die vóór elke PowerShell-opdracht en elke bewerking.
- `docs\index.html`: de installatiepagina. Ze opent de Claude-app met het installatieverzoek, laadt niets van buiten en zet geen cookies.
- `scripts\lees.ps1` zet een Excel- (.xlsx) of Word-bestand (.docx) om in tekst, zonder Excel, Word of Python. Het leest alleen.
- Tests: `tests\test-guard.ps1`, `tests\test-start.ps1`, `tests\test-lees.ps1`, `tests\test-install.ps1`, `tests\test-reserve.ps1`, `tests\test-page.ps1`, `tests\test-assistent.ps1`, `tests\test-controles.ps1`, `tests\test-namen.ps1`, `tests\test-rekenen.ps1`, `tests\test-excel.ps1`, `tests\test-onderhoud.ps1` (Windows PowerShell 5.1).

Bevat geen klantgegevens.
