using System;
using System.Collections.Generic;
using System.IO;
using System.Windows.Forms;

namespace OBDII
{
    public partial class FormReport : Form
    {
        public Vehicle CurrentVehicle { get; set; }
        public List<DetectedError> DetectedErrors { get; set; }

        public FormReport()
        {
            InitializeComponent();
        }

        private void buttonExportToExcel_Click(object sender, EventArgs e)
        {
            try
            {
                string dir = @"C:\Reports";
                Directory.CreateDirectory(dir);

                string path = Path.Combine(dir, "diagnostic_report.xlsx");

                // 1. Створюємо нову книгу
                using (RepExcel excel = new RepExcel())
                {
                    excel.CreateNewBook(path);
                }

                // 2. Відкриваємо створений файл для редагування
                var excelApp = new Microsoft.Office.Interop.Excel.Application();
                var workbook = excelApp.Workbooks.Open(path);
                var sheet = (Microsoft.Office.Interop.Excel.Worksheet)workbook.Sheets["Розрахунки"];

                int row = 1;

                // Заголовок
                sheet.Range["A" + row].Value2 = "Звіт про діагностику";
                sheet.Range["A" + row].Font.Bold = true;
                row += 2;

                // VIN
                sheet.Range["A" + row].Value2 = "VIN:";
                sheet.Range["A" + row].Font.Bold = true;

                sheet.Range["B" + row].Value2 = CurrentVehicle != null ? CurrentVehicle.Vin : "N/A";
                row += 2;

                // Заголовки таблиці
                sheet.Range["A" + row].Value2 = "Код помилки";
                sheet.Range["A" + row].Font.Bold = true;

                sheet.Range["B" + row].Value2 = "Опис";
                sheet.Range["B" + row].Font.Bold = true;

                row++;

                // Заповнення помилок
                if (DetectedErrors != null)
                {
                    foreach (var err in DetectedErrors)
                    {
                        sheet.Range["A" + row].Value2 = err.DtcCodeId.ToString();
                        sheet.Range["B" + row].Value2 = GetDescriptionForCode(err.DtcCodeId);

                        row++;
                    }
                }

                workbook.Save();
                workbook.Close();
                excelApp.Quit();

                MessageBox.Show("Звіт збережено: " + path);
            }
            catch (Exception ex)
            {
                MessageBox.Show("Помилка експорту: " + ex.Message);
            }
        }

        private void buttonImportFromExcel_Click(object sender, EventArgs e)
        {
            try
            {
                string path = @"C:\Reports\diagnostic_report.xlsx";

                var excelApp = new Microsoft.Office.Interop.Excel.Application();
                var workbook = excelApp.Workbooks.Open(path);
                var sheet = (Microsoft.Office.Interop.Excel.Worksheet)workbook.Sheets["Розрахунки"];

                string vin = Convert.ToString(sheet.Range["B3"].Value2);

                workbook.Close();
                excelApp.Quit();

                MessageBox.Show("VIN із файлу: " + vin);
            }
            catch (Exception ex)
            {
                MessageBox.Show("Помилка імпорту: " + ex.Message);
            }
        }

        // TODO: Реальний пошук опису коду
        private string GetDescriptionForCode(int id)
        {
            return "Опис для коду " + id;
        }
    }
}
