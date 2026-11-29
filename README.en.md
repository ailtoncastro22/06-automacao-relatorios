# ⚙️ Monthly Report Automation

[🇧🇷 Português](README.md) · 🇺🇸 English

Every month, 5 branches send their sales spreadsheets in Excel. Someone used to spend **hours** copying, checking and building the report. This script does it all in **seconds**: it consolidates, validates, creates a formatted Excel file and an **executive PDF**, and sends them by email.

![Report preview](outputs/relatorio_previa.png)

## 🖥️ Interactive demo
**[Open the demo →](https://ailtoncastro22.github.io/demos/relatorio_vendas.html?lang=en)** (in English, with a PT/EN switch): the consolidated monthly dashboard and an area where you drop your own spreadsheet and see the validation rules applied on the spot.

To build it locally: `python src/dashboard.py` creates [`outputs/dashboard.html`](outputs/dashboard.html), a self-contained HTML file that opens straight in the browser.

## 🔄 Flow
```mermaid
flowchart LR
    A[📁 Branch spreadsheets<br/>data/entrada/*.xlsx] --> B[Consolidate]
    B --> C{Validate}
    C -- ok --> D[📊 Consolidated Excel<br/>+ summaries]
    C -- ok --> E[📄 Executive PDF<br/>KPIs + charts]
    C -- issue --> F[⚠️ Inconsistencies CSV]
    D & E --> G[✉️ Optional email]
```

## ✅ Automatic checks
- Fully empty rows are removed
- Invalid dates or dates **outside the reference month**
- **Quantity ≤ 0**
- Missing unit price
- Files with **missing columns** are skipped and logged

Each discarded row goes to `outputs/inconsistencias_AAAA_MM.csv` **with the reason**, so the branch can fix it.

## 📦 Outputs
| File | Content |
|---|---|
| [`consolidado_2025_10.xlsx`](outputs/consolidado_2025_10.xlsx) | Sheets: data, by branch, by product, salesperson ranking |
| [`relatorio_2025_10.pdf`](outputs/relatorio_2025_10.pdf) | KPIs, automatic highlights, daily revenue, by branch and by product |
| [`inconsistencias_2025_10.csv`](outputs/inconsistencias_2025_10.csv) | 15 discarded rows and the reason for each |

## ▶️ How to run
```bash
pip install -r requirements.txt
python src/gerar_planilhas_exemplo.py          # creates sample spreadsheets
python src/relatorio.py --ano 2025 --mes 10    # builds Excel + PDF (year, month)
```
To send by email: copy `.env.example` to `.env`, fill it in (with Gmail, use an *app password*) and run with `--enviar-email`.

## ⏰ Scheduling
Without `--ano`/`--mes`, the script automatically processes the **previous month**, ideal for a scheduled run on the 1st.

**Windows (Task Scheduler)**, every 1st at 8 am:
```powershell
schtasks /create /tn "RelatorioVendas" /sc monthly /d 1 /st 08:00 /tr "python C:\path\src\relatorio.py --enviar-email"
```
**Linux/macOS (cron)**:
```
0 8 1 * * cd /path && python src/relatorio.py --enviar-email
```

## 🛠️ Technologies
Python · pandas · openpyxl · ReportLab · Matplotlib · smtplib · argparse · logging

> The code and the static charts and maps are in Portuguese, the language of the original audience; the interactive demo can be switched to English, and this page summarizes the project in English.
