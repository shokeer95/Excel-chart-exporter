# 📊 Excel VBA Chart Exporter

This project is an Excel `.xlsm` (macro-enabled workbook) that automates the process of copying charts from multiple worksheets and exporting them into a neatly formatted PDF.

## 💡 Features

- Automatically collects charts from:
  - `Charts_Daily`
  - `Charts_CurrentMonth`
  - `Charts_YTD`
- Scales and centers each chart for consistent layout
- Outputs a multi-page landscape PDF
- Creates and removes a temporary worksheet for clean execution

## 🔧 Technologies Used

- **Excel VBA (Visual Basic for Applications)**
- `.xlsm` file format for macro support

## 🚀 How It Works

1. **Setup your charts** on the specified sheets.
2. **Run the macro** `ExportAllChartsToPDF`.
3. A temporary worksheet named `TempChartExport` is created.
4. Each chart is copied as an image, placed on its own page.
5. The final PDF is exported to the workbook's directory.

## 📂 File Structure

```plaintext
📁 YourRepo/
├── README.md
├── .gitignore
└── ChartsExportProject.xlsm
