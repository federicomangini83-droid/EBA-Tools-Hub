# Flat Data Model Creator

Il tool converte workbook Excel in ZIP con i mapping raw e exploded. È disponibile sia come pagina web del repository sia come applicazione desktop Windows autonoma.

## App desktop

Leggi [le istruzioni per installare e compilare il setup Windows](desktop/README.md). Il prompt equivalente per Copilot è disponibile in `python/prompt.txt`.

## Esecuzione da riga di comando

Con Python 3.14 e le dipendenze installate da `python/requirements.txt`:

```powershell
cd .\tools\flat-data-model\python
python -m pip install -r requirements.txt
python -m flat_data_model_processor --input "C:\Data\Model.xlsx" --output "C:\Data\Model.zip"
```

Il workbook sorgente non viene modificato. L'archivio contiene `<nome>_raw.csv` e `<nome>_exploded.csv`.

## Test

Dalla root del repository:

```powershell
python -m pip install -r .\tools\flat-data-model\python\requirements.txt
python -m unittest discover -s .\tools\flat-data-model\python -p "test_*.py" -v
```
