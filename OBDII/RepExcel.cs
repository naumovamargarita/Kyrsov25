using System;
using Excel = Microsoft.Office.Interop.Excel;
using System.Globalization;
using System.Runtime.InteropServices;

namespace OBDII
{
    public class RepExcel : IDisposable
    {
        public Excel.Application excelApp;
        private Excel.Workbook workbook;
        private Excel.Worksheet worksheet;

        // Конструктор
        public RepExcel()
        {
            excelApp = new Excel.Application();
            excelApp.Visible = false;
        }

        // Метод створення нової книги
        public void CreateNewBook(string filePath)
        {
            workbook = excelApp.Workbooks.Add();
            worksheet = workbook.ActiveSheet;
            worksheet.Name = "Розрахунки";
            workbook.SaveAs(filePath);
            workbook.Close();
            excelApp.Quit();
        }

        // Метод запису даних у клітинку
        public void SetValue(string sheetName, string cell, string value, bool bold = false)
        {
            workbook = excelApp.Workbooks[1];
            worksheet = (Excel.Worksheet)workbook.Sheets[sheetName];
            Excel.Range range = worksheet.get_Range(cell, cell);
            range.Value2 = value;
            if (bold) range.Font.Bold = true;
        }

        // Метод читання даних з клітинки
        public string GetValue(string sheetName, string cell)
        {
            workbook = excelApp.Workbooks[1];
            worksheet = (Excel.Worksheet)workbook.Sheets[sheetName];
            Excel.Range range = worksheet.get_Range(cell, cell);
            return Convert.ToString(range.Value2);
        }

        // Звільнення ресурсів
        public void Dispose()
        {
            if (workbook != null) Marshal.ReleaseComObject(workbook);
            if (worksheet != null) Marshal.ReleaseComObject(worksheet);
            if (excelApp != null) Marshal.ReleaseComObject(excelApp);
            workbook = null;
            worksheet = null;
            excelApp = null;
            GC.Collect();
        }
    }
}
