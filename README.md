# DataTable to Excel

Lightweight C# helper for exporting a DataTable to an Excel file.

This project provides a simple way to create an Excel file from a DataTable, including automatic column headers, data rows, and formatted Excel tables.

## Functionality

* Export `DataTable` to Excel file
* Automatically write column headers
* Write all rows from the DataTable
* Create a formatted Excel table
* Auto-fit columns
* Automatically create output directory if it does not exist

---

## Example

```csharp
using System.Data;
using DataTableToExcel;

var table = new DataTable();
table.Columns.Add("Name");
table.Columns.Add("Score");

table.Rows.Add("Vuk", 1200);
table.Rows.Add("Ana", 950);

using var exporter = new ExcelExporter();
exporter.Export(
    table,
    @"C:\Exports\games.xlsx",
    "Games",
    "GamesTable");
```

---

## Result

The exported Excel file will:

* Contain all DataTable columns and rows
* Include a formatted Excel table
* Have automatically adjusted column widths

---

## Notes

* Uses `Microsoft.Office.Interop.Excel`
* Requires Microsoft Excel installed on the machine
* Designed for simple export scenarios
* Not intended as a full reporting solution

---

## Additional note

This project was created as a lightweight utility for exporting tabular data to Excel in a clean and structured way.
