using System;
using System.Data;
using System.IO;
using System.Runtime.Versioning;
using Excel = Microsoft.Office.Interop.Excel;

namespace DataTableToExcel
{
    /// <summary>
    /// Exports a DataTable to an Excel file and creates a formatted Excel table.
    /// </summary>
    [SupportedOSPlatform("windows")]
    public class ExcelExporter : IDisposable
    {
        private Excel.Application? _excelApp;
        private Excel.Workbook? _workbook;
        private Excel.Worksheet? _worksheet;
        private bool _disposed;

        /// <summary>
        /// Exports a DataTable to an Excel file.
        /// </summary>
        /// <param name="table">Source DataTable.</param>
        /// <param name="filePath">Full output file path.</param>
        /// <param name="worksheetName">Worksheet name.</param>
        /// <param name="tableName">Excel table name.</param>
        public void Export(
            DataTable table,
            string filePath,
            string worksheetName = "Sheet1",
            string tableName = "ExportTable")
        {
            ThrowIfDisposed();

            ArgumentNullException.ThrowIfNull(table);

            if (table.Columns.Count == 0)
                throw new ArgumentException("The DataTable has no columns.", nameof(table));

            if (string.IsNullOrWhiteSpace(filePath))
                throw new ArgumentException("File path cannot be null or empty.", nameof(filePath));

            if (string.IsNullOrWhiteSpace(worksheetName))
                throw new ArgumentException("Worksheet name cannot be null or empty.", nameof(worksheetName));

            if (string.IsNullOrWhiteSpace(tableName))
                throw new ArgumentException("Table name cannot be null or empty.", nameof(tableName));

            EnsureDirectoryExists(filePath);

            _excelApp = new Excel.Application();
            _workbook = _excelApp.Workbooks.Add();
            _worksheet = (Excel.Worksheet)_workbook.ActiveSheet;

            _worksheet.Name = worksheetName;

            WriteHeaders(table);
            WriteRows(table);
            CreateExcelTable(table, tableName);
            AutoFitColumns();

            _workbook.SaveAs(filePath);
            _workbook.Close(false);
            _excelApp.Quit();

            ReleaseExcelObjects();
        }

        private void WriteHeaders(DataTable table)
        {
            for (int columnIndex = 0; columnIndex < table.Columns.Count; columnIndex++)
            {
                _worksheet!.Cells[1, columnIndex + 1] = table.Columns[columnIndex].ColumnName;
            }
        }

        private void WriteRows(DataTable table)
        {
            for (int rowIndex = 0; rowIndex < table.Rows.Count; rowIndex++)
            {
                for (int columnIndex = 0; columnIndex < table.Columns.Count; columnIndex++)
                {
                    _worksheet!.Cells[rowIndex + 2, columnIndex + 1] = table.Rows[rowIndex][columnIndex];
                }
            }
        }

        private void CreateExcelTable(DataTable table, string tableName)
        {
            int rowCount = table.Rows.Count + 1;
            int columnCount = table.Columns.Count;

            Excel.Range startCell = _worksheet!.Cells[1, 1];
            Excel.Range endCell = _worksheet.Cells[rowCount, columnCount];
            Excel.Range range = _worksheet.Range[startCell, endCell];

            Excel.ListObject excelTable = _worksheet.ListObjects.Add(
                Excel.XlListObjectSourceType.xlSrcRange,
                range,
                Type.Missing,
                Excel.XlYesNoGuess.xlYes,
                Type.Missing);

            excelTable.Name = tableName;
            excelTable.TableStyle = "TableStyleMedium2";
        }

        private void AutoFitColumns()
        {
            _worksheet!.Columns.AutoFit();
        }

        private static void EnsureDirectoryExists(string filePath)
        {
            string? directory = Path.GetDirectoryName(filePath);

            if (!string.IsNullOrWhiteSpace(directory) && !Directory.Exists(directory))
            {
                Directory.CreateDirectory(directory);
            }
        }

        private void ReleaseExcelObjects()
        {
            if (_worksheet != null)
            {
                System.Runtime.InteropServices.Marshal.ReleaseComObject(_worksheet);
                _worksheet = null;
            }

            if (_workbook != null)
            {
                System.Runtime.InteropServices.Marshal.ReleaseComObject(_workbook);
                _workbook = null;
            }

            if (_excelApp != null)
            {
                System.Runtime.InteropServices.Marshal.ReleaseComObject(_excelApp);
                _excelApp = null;
            }

            GC.Collect();
            GC.WaitForPendingFinalizers();
        }

        /// <summary>
        /// Releases resources used by the exporter.
        /// </summary>
        public void Dispose()
        {
            Dispose(true);
            GC.SuppressFinalize(this);
        }

        /// <summary>
        /// Core dispose method.
        /// </summary>
        /// <param name="disposing">Indicates whether managed resources should be disposed.</param>
        protected virtual void Dispose(bool disposing)
        {
            if (_disposed) return;

            ReleaseExcelObjects();
            _disposed = true;
        }

        /// <summary>
        /// Finalizer.
        /// </summary>
        ~ExcelExporter()
        {
            Dispose(false);
        }

        private void ThrowIfDisposed()
        {
            ObjectDisposedException.ThrowIf(_disposed, this);
        }
    }
}