# Sea Pricing Rate Filler

Small desktop app for filling a `Sea Pricing` workbook from a source rate sheet.

## What it does

- auto-detects a likely source sheet and key columns
- lets the user confirm or fix the detected layout before filling
- fills the `Sea Pricing` sheet in the destination workbook
- always writes actual port names for `POL`, `POD`, and `TRANSIT PORT`
- leaves `GROUP COMMODITY` blank
- fills `20'DC`, `40'DC`, and `40'HC`

## Files

- [rate_sheet_tool.py](./rate_sheet_tool.py)
- [launch_rate_sheet_tool.bat](./launch_rate_sheet_tool.bat)
- [requirements.txt](./requirements.txt)

## Run it

1. Install Python 3.
2. Install the dependency:

```powershell
pip install -r requirements.txt
```

3. Start the app:

```powershell
python rate_sheet_tool.py
```

Or double-click:

```text
launch_rate_sheet_tool.bat
```

## How coworkers use it

1. Choose the source rate sheet.
2. Choose the SeaPricing file to fill.
3. Choose the output file.
4. Click `Detect Source Layout`.
5. Confirm the detected sheet, header row, mode, and columns. Adjust them if needed.
6. Click `Fill Rates`.
7. The completed workbook opens automatically after the save finishes.

## Optional command-line mode

```powershell
python rate_sheet_tool.py --source "SourceRates.xlsx" --template "SeaPricing.xlsx" --output "SeaPricing_filled.xlsx"
```
