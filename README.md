# renovatie-assistent

Werkregels en bewaking voor een renovatie-assistent in Claude (Claude Code-plugins).

- `assistent-basis`: werkregels bij de start, bewaking van verwijderen en Outlook, en een proefrit.
- `install.ps1` zet de catalogus en het pakket klaar voor één werkmap; het verwijderscript zit in het pakket.
- `docs\index.html`: de installatiepagina. Ze opent de Claude-app met het installatieverzoek, laadt niets van buiten en zet geen cookies.
- Tests: `tests\test-guard.ps1`, `tests\test-start.ps1`, `tests\test-install.ps1`, `tests\test-page.ps1` (Windows PowerShell 5.1).

Bevat geen klantgegevens.
