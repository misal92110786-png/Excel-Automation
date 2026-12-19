# Excel Studio

## Start it
Double-click `run_app.bat`   (or:  python -m streamlit run app.py)

## Install (once)
    python -m pip install -r requirements.txt
Only for the AI Assistant page:   python -m pip install anthropic

## The idea: everything goes INTO your workbook
Open your Excel file. Every change you make is written into that same workbook:
  - Clean / Transform  update the data sheet in place (your header colors, widths and other sheets are kept)
  - Calculated columns are saved as live Excel formulas (for example =E2*F2)
  - Pivot, Charts, Compare, Validate, Split, Lookup results are ADDED as sheets or charts
  - A "Change log" sheet records what was done
The sidebar "Workbook" panel lists every sheet and has the Save / Download button.

Two ways to open a file (Data source):
  Upload              work on a copy; click "Download updated file" at the end (same file name)
  From this computer  paste the file path; changes are saved straight into the file automatically.
                      A backup copy (name_backup_DATE.xlsx) is made before the first save.
                      Close the file in Excel while you work, or saving will say it cannot write.

## Charts
Pick the type, columns, title and axis names. Choose a palette or choose EVERY color yourself,
or give each bar its own color. The chart is added to a new sheet, next to the data, or on any sheet.

## Good to know
- Pivot tables are written as formatted tables (values), not Excel PivotTable objects.
- Formulas need Excel to calculate; they show values after you open the file in Excel.
- Shapes, text boxes and slicers in your file cannot be kept; the app warns you.
- Old .xls and .csv files are saved as a new .xlsx.

## Files (keep them all in ONE folder)
app.py  style.py  core.py  run_batch.py  run_app.bat  test_core.py
recipes\   your saved recipes (created automatically)

## Automation page
Save the steps as a named recipe, then: Run on files (ZIP of results), Watch a folder (background),
or Schedule (creates the .bat and gives one command for Windows Task Scheduler).
Batch runs also update each workbook in place and keep its other sheets.

## AI key (only for the AI Assistant page)
Sidebar > Settings > AI assistant key. Create the key at platform.claude.com > API keys.

## Command line
    python run_batch.py recipes\monthly.json --input "D:\incoming" --output "D:\done"
    --merge  one combined result    --totals  Total row    --watch  keep running