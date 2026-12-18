# Flat Data Model Creator per Windows

L'app desktop elabora in locale un workbook `.xlsx` e crea uno ZIP con due CSV:

- `*_raw.csv`: mapping estratto dal workbook;
- `*_exploded.csv`: mapping con `Cod_Dest3` separato per valore e formule `SUM(...)` risolte fino alle righe di dettaglio.

Non richiede browser, server, connessione a GitHub o installazione di Excel sul PC di destinazione.

## Installare

Scarica `FlatDataModelCreator-X.Y.Z-windows-x64-Setup.exe` dalla cartella `dist` dopo la build, quindi avvialo come utente normale. Il setup installa l'app in `%LOCALAPPDATA%\Programs\FlatDataModelCreator` e crea una voce nel menu Start. Non richiede privilegi amministrativi né Python sul PC di destinazione. Per rimuoverla, usa **App installate** di Windows.

## Compilare il setup in locale

La build richiede Windows x64, CPython 3.14 x64 con Tcl/Tk, PowerShell e accesso Internet per scaricare le dipendenze di build e NSIS. L'app installata elabora i file offline. Dalla root del repository:

```powershell
.\tools\flat-data-model\desktop\build.ps1
```

Il primo avvio crea un ambiente isolato in `desktop\.build`, installa le dipendenze bloccate a versioni precise, esegue i test del processore, crea l'eseguibile one-file con PyInstaller, ne verifica il funzionamento con un workbook temporaneo e genera il setup NSIS. I file risultanti sono:

- `tools\flat-data-model\desktop\dist\FlatDataModelCreator-1.0.0-windows-x64-Setup.exe`
- `tools\flat-data-model\desktop\dist\FlatDataModelCreator-windows-x64-Setup.exe` (nome stabile per il link di download)
- lo stesso nome con estensione `.sha256` per la verifica d'integrità.

Per verificare il checksum:

```powershell
Get-FileHash .\tools\flat-data-model\desktop\dist\FlatDataModelCreator-1.0.0-windows-x64-Setup.exe -Algorithm SHA256
```

Per ricostruire usando un altro interprete Python 3.14 x64:

```powershell
.\tools\flat-data-model\desktop\build.ps1 -Python "C:\Path\To\Python314\python.exe"
```

## Pubblicare una release

Dopo il merge su `main`, crea e invia un tag per la versione indicata in `VERSION`:

```powershell
git fetch origin
git tag -a flat-data-model-v1.0.0 origin/main -m "Flat Data Model Creator 1.0.0"
git push origin flat-data-model-v1.0.0
```

Il workflow `.github/workflows/flat-data-model-desktop-release.yml` esegue test e build su Windows, quindi crea una **draft release** con installer versionato, nome stabile e checksum. Controlla la bozza nella sezione **Releases** e pubblicala: da quel momento il collegamento di download nella pagina del tool punta all'ultima release pubblicata. Il tag deve corrispondere a `VERSION`; aggiorna entrambi quando prepari una nuova versione.

Il setup non è firmato digitalmente; il checksum verifica l'integrità del file, non l'identità dell'autore. Non è previsto un aggiornamento automatico.
