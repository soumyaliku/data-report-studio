# Data Report Studio

Data Report Studio is a Python desktop app for people who work with spreadsheets. Open an Excel or CSV file, check the data, and build a grouped report without writing formulas or code. The app processes files locally.

![Regional net sales as a pie chart in Data Report Studio](screenshots/regional-sales-chart.webp)

## Try the sales demo

The [sample workbook](examples/Electronics_Sales.xlsx) contains 600 electronics orders across five Indian regions from April through September 2026. Which region contributed the most net sales, and did it still lead when the analysis was limited to online orders in July–September?

1. Click **Browse**, open the sample workbook, choose the **Sales** worksheet, and click **Read**. **Data quality** shows missing cells, duplicate rows, and failed type conversions.
2. Set **Group By** to **Region**, **Aggregation** to **Sum**, and **Value Column** to **Net Sales (INR)**. Click **Preview Report**. West leads with **₹33,43,191.00**, or **33.7%** of net sales.
3. Set **Category** to **Sales Channel**, **Value** to **Online**, and **Date column** to **Order Date**. Enter **2026-07-01** through **2026-09-30** and click **Preview Report** again. The selection contains **140 orders**. West still leads at **₹6,63,653.50**, followed by North at **₹5,11,046.60**.
4. Use **Export Excel** or **Export CSV** to save the grouped report. In **Chart Preview**, choose a chart type, click **Preview Chart**, then **Export PNG**. Exports are saved beside the input file.

## Run locally

From the project folder, use Python 3.12 with Tkinter installed.

```bash
python -m pip install -r requirements.txt
python data_analyzer.py
```

On Windows, you can use `py` in place of `python`. To check that Tkinter is installed, run `python -m tkinter`. A small test window should open.

## Screenshots

| View | What it shows |
| --- | --- |
| [Data preview](screenshots/data-preview.webp) | The first 100 rows of the sample, including order IDs with leading zeros |
| [Data quality](screenshots/data-quality.webp) | Inferred column types, missing cells, failed conversions, and duplicate counts |
| [Regional report](screenshots/regional-report.webp) | Net sales ranked across all five regions |
| [Filtered report](screenshots/filtered-online-sales.webp) | Regional totals for online orders from July through September |
| [Chart preview](screenshots/regional-sales-chart.webp) | Each region’s share of net sales |
| [Source in VS Code](screenshots/source-in-vscode.webp) | The Python implementation behind the app |

## Implementation

Tkinter handles the desktop interface, pandas groups and filters the data, and Matplotlib draws horizontal bar, column, line, and pie charts. The app reads CSV, XLSX, XLSM, and XLS files. Reports support sum, average, median, minimum, maximum, and count.

Built by **Soumya Ranjan Sahoo** with AI-assisted development, inspired by Satish Dhawale’s data analysis project.
