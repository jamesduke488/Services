using System;
using System.Data;
using System.Diagnostics;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text.RegularExpressions;
using MSEXL = Microsoft.Office.Interop.Excel;

namespace Services
{
    public class ExcelService : IDisposable
    {
        private MSEXL.Application _excelApp;
        private MSEXL.Workbook _workbook;
        private bool _disposed;

        public void OpenWorkbook(string filePath)
        {
            EnsureNotDisposed();

            if (!File.Exists(filePath))
            {
                throw new FileNotFoundException("Workbook not found.", filePath);
            }

            if (_excelApp != null || _workbook != null)
            {
                Close();
            }

            MSEXL.Workbooks workbooks = null;

            try
            {
                _excelApp = new MSEXL.Application
                {
                    Visible = false,
                    DisplayAlerts = false
                };

                workbooks = _excelApp.Workbooks;
                _workbook = workbooks.Open(filePath);
            }
            catch
            {
                Close();
                throw;
            }
            finally
            {
                ReleaseComObject(workbooks);
            }
        }

        public bool MacroExists(string macroName)
        {
            EnsureWorkbookIsOpen();

            string procedureName = NormalizeMacroName(macroName);
            if (string.IsNullOrEmpty(procedureName))
            {
                return false;
            }

            object vbProject = null;
            object vbComponents = null;

            try
            {
                vbProject = _workbook.GetType().InvokeMember("VBProject", BindingFlags.GetProperty, null, _workbook, null);
                vbComponents = vbProject.GetType().InvokeMember("VBComponents", BindingFlags.GetProperty, null, vbProject, null);

                int componentCount = Convert.ToInt32(vbComponents.GetType().InvokeMember("Count", BindingFlags.GetProperty, null, vbComponents, null));
                for (int index = 1; index <= componentCount; index++)
                {
                    object component = null;
                    object codeModule = null;

                    try
                    {
                        component = vbComponents.GetType().InvokeMember("Item", BindingFlags.GetProperty, null, vbComponents, new object[] { index });
                        codeModule = component.GetType().InvokeMember("CodeModule", BindingFlags.GetProperty, null, component, null);

                        int lineCount = Convert.ToInt32(codeModule.GetType().InvokeMember("CountOfLines", BindingFlags.GetProperty, null, codeModule, null));
                        if (lineCount <= 0)
                        {
                            continue;
                        }

                        string code = codeModule.GetType().InvokeMember("Lines", BindingFlags.InvokeMethod, null, codeModule, new object[] { 1, lineCount }) as string;
                        if (ContainsProcedureDeclaration(code, procedureName))
                        {
                            return true;
                        }
                    }
                    finally
                    {
                        ReleaseComObject(codeModule);
                        ReleaseComObject(component);
                    }
                }

                return false;
            }
            catch (TargetInvocationException ex)
            {
                throw new InvalidOperationException("Unable to inspect the VBA project. Enable trusted access to the VBA project object model in Excel.", ex.InnerException ?? ex);
            }
            catch (COMException ex)
            {
                throw new InvalidOperationException("Unable to inspect the VBA project. Enable trusted access to the VBA project object model in Excel.", ex);
            }
            finally
            {
                ReleaseComObject(vbComponents);
                ReleaseComObject(vbProject);
            }
        }

        private MSEXL.Worksheet GetWorksheet(string sheetName)
        {
            if (string.IsNullOrEmpty(WorksheetExists(sheetName)))
            {
                throw new ArgumentException(string.Format("Worksheet '{0}' was not found.", sheetName));
            }

            return (MSEXL.Worksheet)_workbook.Worksheets[sheetName];
        }

        public object GetCellValue(string sheetName, int row, int col)
        {
            EnsureWorkbookIsOpen();

            MSEXL.Worksheet worksheet = null;
            MSEXL.Range cell = null;

            try
            {
                worksheet = GetWorksheet(sheetName);
                cell = (MSEXL.Range)worksheet.Cells[row, col];
                return cell.Value2;
            }
            finally
            {
                ReleaseComObject(cell);
                ReleaseComObject(worksheet);
            }
        }

        public void SetCellValue(string sheetName, int row, int col, object value)
        {
            EnsureWorkbookIsOpen();

            MSEXL.Worksheet worksheet = null;
            MSEXL.Range cell = null;

            try
            {
                worksheet = GetWorksheet(sheetName);
                cell = (MSEXL.Range)worksheet.Cells[row, col];
                cell.Value2 = value;
            }
            finally
            {
                ReleaseComObject(cell);
                ReleaseComObject(worksheet);
            }
        }

        public System.Data.DataTable ReadWorksheetToDataTable(string sheetName, int maxHeaders = 80)
        {
            EnsureWorkbookIsOpen();

            MSEXL.Worksheet worksheet = null;
            MSEXL.Range usedRange = null;
            var dataTable = new System.Data.DataTable();

            try
            {
                worksheet = GetWorksheet(sheetName);
                usedRange = worksheet.UsedRange;

                int rowCount = usedRange.Rows.Count;
                int colCount = maxHeaders;

                for (int col = 1; col <= colCount; col++)
                {
                    dataTable.Columns.Add(string.Format("Column_{0}", col));
                }

                for (int row = 2; row <= rowCount; row++)
                {
                    DataRow dataRow = dataTable.NewRow();

                    for (int col = 1; col <= colCount; col++)
                    {
                        MSEXL.Range cell = null;
                        try
                        {
                            cell = (MSEXL.Range)usedRange.Cells[row, col];
                            object cellValue = cell.Value2;
                            dataRow[col - 1] = cellValue == null ? string.Empty : cellValue.ToString();
                        }
                        finally
                        {
                            ReleaseComObject(cell);
                        }
                    }

                    if (row == 35)
                    {
                        Debug.WriteLine(dataRow[15]);
                    }

                    dataTable.Rows.Add(dataRow);
                }
            }
            finally
            {
                ReleaseComObject(usedRange);
                ReleaseComObject(worksheet);
            }

            return dataTable;
        }

        public void RunMacro(string macroName)
        {
            EnsureWorkbookIsOpen();

            _excelApp.Run(macroName);
        }

        public void Save()
        {
            EnsureWorkbookIsOpen();
            _workbook.Save();
        }

        public void SaveAs(string outputPath, int fileFormat = 52)
        {
            EnsureWorkbookIsOpen();
            _workbook.SaveAs(outputPath, fileFormat);
        }

        public void SaveAsCsv(string outputPath)
        {
            EnsureWorkbookIsOpen();
            _workbook.SaveAs(outputPath, 6);
        }

        public void SaveSheetAsCsv(string sheetName, string outputPath)
        {
            EnsureWorkbookIsOpen();

            MSEXL.Worksheet worksheet = null;

            try
            {
                worksheet = GetWorksheet(sheetName);
                worksheet.SaveAs(outputPath, 6);
            }
            finally
            {
                ReleaseComObject(worksheet);
            }
        }

        private void EnsureWorkbookIsOpen()
        {
            EnsureNotDisposed();

            if (_excelApp == null || _workbook == null)
            {
                throw new InvalidOperationException("No workbook is currently open.");
            }
        }

        private void EnsureNotDisposed()
        {
            if (_disposed)
            {
                throw new ObjectDisposedException("ExcelService");
            }
        }

        public string WorksheetExists(string sheetName)
        {
            EnsureWorkbookIsOpen();

            MSEXL.Sheets worksheets = null;
            try
            {
                worksheets = _workbook.Worksheets;
                int worksheetCount = worksheets.Count;

                for (int index = 1; index <= worksheetCount; index++)
                {
                    MSEXL.Worksheet worksheet = null;
                    try
                    {
                        worksheet = (MSEXL.Worksheet)worksheets[index];
                        if (worksheet.Name.Contains(sheetName))
                        {
                            return worksheet.Name;
                        }
                    }
                    finally
                    {
                        ReleaseComObject(worksheet);
                    }
                }
            }
            finally
            {
                ReleaseComObject(worksheets);
            }

            return string.Empty;
        }

        private string NormalizeMacroName(string macroName)
        {
            if (string.IsNullOrWhiteSpace(macroName))
            {
                return string.Empty;
            }

            string trimmed = macroName.Trim();

            int bangIndex = trimmed.LastIndexOf('!');
            if (bangIndex >= 0 && bangIndex < trimmed.Length - 1)
            {
                trimmed = trimmed.Substring(bangIndex + 1);
            }

            int dotIndex = trimmed.LastIndexOf('.');
            if (dotIndex >= 0 && dotIndex < trimmed.Length - 1)
            {
                trimmed = trimmed.Substring(dotIndex + 1);
            }

            return trimmed.Trim();
        }

        private bool ContainsProcedureDeclaration(string code, string procedureName)
        {
            if (string.IsNullOrEmpty(code) || string.IsNullOrEmpty(procedureName))
            {
                return false;
            }

            string pattern = string.Format(@"(?im)^\s*(?:(?:Public|Private|Friend|Static|Global)\s+)?(?:Sub|Function)\s+{0}\b", Regex.Escape(procedureName));
            return Regex.IsMatch(code, pattern);
        }

        private void ReleaseComObject(object comObject)
        {
            if (comObject == null)
            {
                return;
            }

            try
            {
                if (Marshal.IsComObject(comObject))
                {
                    Marshal.FinalReleaseComObject(comObject);
                }
            }
            catch (Exception ex)
            {
                Debug.WriteLine("Failed to release COM object: " + ex.Message);
            }
        }

        public void KillAllExcelProcesses()
        {
            foreach (var process in Process.GetProcessesByName("EXCEL"))
            {
                try
                {
                    process.Kill();
                }
                catch (Exception ex)
                {
                    Debug.WriteLine(string.Format("Failed to kill Excel process (ID: {0}): {1}", process.Id, ex.Message));
                }
            }
        }

        public void Close()
        {
            MSEXL.Workbook workbook = _workbook;
            MSEXL.Application excelApp = _excelApp;

            _workbook = null;
            _excelApp = null;

            if (workbook != null)
            {
                try
                {
                    workbook.Close(0);
                }
                catch (Exception ex)
                {
                    Debug.WriteLine("Failed to close workbook: " + ex.Message);
                }
                finally
                {
                    ReleaseComObject(workbook);
                }
            }

            if (excelApp != null)
            {
                try
                {
                    excelApp.Quit();
                }
                catch (Exception ex)
                {
                    Debug.WriteLine("Failed to quit Excel: " + ex.Message);
                }
                finally
                {
                    ReleaseComObject(excelApp);
                }
            }
        }

        public void Dispose()
        {
            if (_disposed)
            {
                return;
            }

            try
            {
                Close();
            }
            finally
            {
                _disposed = true;
                GC.Collect();
                GC.WaitForPendingFinalizers();
                GC.Collect();
                GC.WaitForPendingFinalizers();
                GC.SuppressFinalize(this);
            }
        }
    }
}
