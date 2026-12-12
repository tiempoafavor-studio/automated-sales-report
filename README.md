# Automated Daily Sales & Inventory Report

A Python script that turns raw sales data into a formatted Excel report every morning, with no manual work.

## The problem

Small online stores often spend hours each week copying sales into spreadsheets, calculating profit by hand and checking stock product by product. Stockouts are noticed too late, especially when restocking takes weeks.

## What it does

Every day at 8:00 a.m., the script reads the product catalog and sales history and produces an Excel report with four sheets:

| Sheet | What it shows |
| --- | --- |
| Summary | Revenue, profit and units for the last day and the last 30 days |
| Top products | Best sellers by revenue and profit |
| By channel | Orders and revenue per sales channel |
| Inventory | Days of stock left per product, with color-coded alerts |

Inventory alerts:
- 🔴 **Urgent:** stock is at or below the minimum
- 🟡 **Restock soon:** less than 7 days of stock left
- 🟢 **OK**

## Tech

Python · pandas · openpyxl · Windows Task Scheduler

## How to run it

1. Create a virtual environment and install dependencies:

python -m venv venv
venv\Scripts\activate
pip install -r requirements.txt

2. Generate sample data (fictional store, reproducible):

python generar_datos.py

3. Build the report:

python reporte.py

The report is saved in `reportes/` with the date in its name.
4. Optional: schedule `ejecutar_reporte.bat` in Windows Task Scheduler to run daily. Output and errors are logged to `registro.txt`.

## Adapting it to a real business

The logic is separate from the configuration. For a new client, only the inputs change: their export file (Excel, CSV or an API), their stock thresholds and their brand colors. In production it runs on a cloud server instead of a local PC.

*All data in this demo is fictional.*