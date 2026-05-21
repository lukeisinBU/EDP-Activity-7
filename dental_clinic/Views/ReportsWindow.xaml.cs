using dental_clinic.Database;
using System.Collections.Generic;
using System.Windows;
using MySql.Data.MySqlClient;
using Excel = Microsoft.Office.Interop.Excel;
using System.Runtime.InteropServices;
using System;
using System.IO;

namespace dental_clinic.Views
{
    public partial class ReportsWindow : Window
    {
        public ReportsWindow()
        {
            InitializeComponent();

            LoadAppointments();
            LoadPatients();
            LoadPayments();
        }

        // ================= APPOINTMENTS =================
        private void LoadAppointments()
        {
            List<AppointmentReport> list = new List<AppointmentReport>();

            using (MySqlConnection conn = DbConnection.GetConnection())
            {
                conn.Open();

                string query = "SELECT * FROM appointments";
                MySqlCommand cmd = new MySqlCommand(query, conn);
                MySqlDataReader reader = cmd.ExecuteReader();

                while (reader.Read())
                {
                    list.Add(new AppointmentReport
                    {
                        AppointmentId = reader["appointment_id"].ToString(),
                        PatientName = reader["patient_name"].ToString(),
                        Service = reader["service"].ToString(),
                        Dentist = reader["dentist"].ToString(),
                        Date = reader["appointment_date"].ToString(),
                        Status = reader["status"].ToString()
                    });
                }
            }

            dgAppointments.ItemsSource = list;
        }

        // ================= PATIENTS =================
        private void LoadPatients()
        {
            List<PatientReport> list = new List<PatientReport>();

            using (MySqlConnection conn = DbConnection.GetConnection())
            {
                conn.Open();

                string query = "SELECT * FROM patients";
                MySqlCommand cmd = new MySqlCommand(query, conn);
                MySqlDataReader reader = cmd.ExecuteReader();

                while (reader.Read())
                {
                    list.Add(new PatientReport
                    {
                        PatientId = reader["patient_id"].ToString(),
                        FullName = reader["fullname"].ToString(),
                        Age = reader["age"].ToString(),
                        Gender = reader["gender"].ToString(),
                        ContactNumber = reader["contact_number"].ToString()
                    });
                }
            }

            dgPatients.ItemsSource = list;
        }

        // ================= PAYMENTS =================
        private void LoadPayments()
        {
            List<PaymentReport> list = new List<PaymentReport>();

            using (MySqlConnection conn = DbConnection.GetConnection())
            {
                conn.Open();

                string query = "SELECT * FROM payments";
                MySqlCommand cmd = new MySqlCommand(query, conn);
                MySqlDataReader reader = cmd.ExecuteReader();

                while (reader.Read())
                {
                    list.Add(new PaymentReport
                    {
                        PaymentId = reader["payment_id"].ToString(),
                        PatientName = reader["patient_name"].ToString(),
                        Service = reader["service"].ToString(),
                        Amount = reader["amount"].ToString(),
                        PaymentDate = reader["payment_date"].ToString()
                    });
                }
            }

            dgPayments.ItemsSource = list;
        }

        // ================= BACK =================
        private void Back_Click(object sender, RoutedEventArgs e)
        {
            DashboardWindow dashboard = new DashboardWindow();
            dashboard.Show();
            this.Close();
        }

        // ================= NAVIGATION FROM SIDEBAR =================
        private void Dashboard_Click(object sender, RoutedEventArgs e)
        {
            DashboardWindow dashboard = new DashboardWindow();
            dashboard.Show();
            this.Close();
        }

        private void Users_Click(object sender, RoutedEventArgs e)
        {
            UsersWindow users = new UsersWindow();
            users.Show();
            this.Close();
        }

        private void BtnLogout_Click(object sender, RoutedEventArgs e)
        {
            LoginWindow login = new LoginWindow();
            login.Show();
            this.Close();
        }

        // ================= DESIGN METHOD =================
        private void FormatWorksheet(Excel.Worksheet sheet, int totalColumns, int lastRow)
        {
            // TITLE
            Excel.Range title = sheet.Range[sheet.Cells[1, 1], sheet.Cells[1, totalColumns]];
            title.Merge();
            title.Value = "SMILE BUDDY DENTAL CLINIC";
            title.Font.Size = 18;
            title.Font.Bold = true;
            title.HorizontalAlignment = Excel.XlHAlign.xlHAlignCenter;

            // SUBTITLE
            Excel.Range subtitle = sheet.Range[sheet.Cells[2, 1], sheet.Cells[2, totalColumns]];
            subtitle.Merge();
            subtitle.Font.Size = 13;
            subtitle.Font.Bold = true;
            subtitle.HorizontalAlignment = Excel.XlHAlign.xlHAlignCenter;

            // HEADER DESIGN
            Excel.Range header = sheet.Range[sheet.Cells[4, 1], sheet.Cells[4, totalColumns]];
            header.Font.Bold = true;
            header.Interior.Color = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.LightSkyBlue);
            header.HorizontalAlignment = Excel.XlHAlign.xlHAlignCenter;

            // BORDERS
            Excel.Range tableRange = sheet.Range[sheet.Cells[4, 1], sheet.Cells[lastRow - 1, totalColumns]];
            tableRange.Borders.LineStyle = Excel.XlLineStyle.xlContinuous;

            // AUTO FIT COLUMNS
            sheet.Columns.AutoFit();

            // ROW HEIGHT
            sheet.Rows.AutoFit();

            // CENTER ALIGN
            tableRange.HorizontalAlignment = Excel.XlHAlign.xlHAlignCenter;

            // LOGO
            try
            {
                string logoPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Assets", "tooth.png");

                if (File.Exists(logoPath))
                {
                    sheet.Shapes.AddPicture(
                        logoPath,
                        Microsoft.Office.Core.MsoTriState.msoFalse,
                        Microsoft.Office.Core.MsoTriState.msoCTrue,
                        10,
                        5,
                        70,
                        70
                    );
                }
            }
            catch
            {

            }
        }

        // ================= EXPORT APPOINTMENTS =================
        private void ExportAppointments_Click(object sender, RoutedEventArgs e)
        {
            Excel.Application excel = new Excel.Application();
            Excel.Workbook workbook = excel.Workbooks.Add();
            Excel.Worksheet sheet1 = workbook.Sheets[1];

            sheet1.Name = "Appointments";

            sheet1.Cells[2, 1] = "APPOINTMENT REPORT";

            // HEADERS
            sheet1.Cells[4, 1] = "ID";
            sheet1.Cells[4, 2] = "Patient";
            sheet1.Cells[4, 3] = "Service";
            sheet1.Cells[4, 4] = "Dentist";
            sheet1.Cells[4, 5] = "Date";
            sheet1.Cells[4, 6] = "Status";

            int row = 5;

            foreach (AppointmentReport item in dgAppointments.Items)
            {
                if (item == null) continue;

                sheet1.Cells[row, 1] = item.AppointmentId;
                sheet1.Cells[row, 2] = item.PatientName;
                sheet1.Cells[row, 3] = item.Service;
                sheet1.Cells[row, 4] = item.Dentist;
                sheet1.Cells[row, 5] = item.Date;
                sheet1.Cells[row, 6] = item.Status;

                row++;
            }

            // SIGNATURES
            sheet1.Cells[row + 2, 5] = "Prepared by:";
            sheet1.Cells[row + 3, 5] = "Admin";

            sheet1.Cells[row + 2, 6] = "Approved by:";
            sheet1.Cells[row + 3, 6] = "____________";

            // FORMAT
            FormatWorksheet(sheet1, 6, row);

            // GRAPH SHEET
            Excel.Worksheet sheet2 = workbook.Sheets.Add();
            sheet2.Name = "Graph";

            // COUNT STATUS
            int completed = 0;
            int pending = 0;
            int cancelled = 0;

            foreach (AppointmentReport item in dgAppointments.Items)
            {
                if (item == null) continue;

                string status = item.Status.ToLower();

                if (status == "completed")
                    completed++;

                else if (status == "pending")
                    pending++;

                else if (status == "cancelled")
                    cancelled++;
            }

            // GRAPH DATA
            sheet2.Cells[1, 1] = "Status";
            sheet2.Cells[1, 2] = "Count";

            sheet2.Cells[2, 1] = "Completed";
            sheet2.Cells[2, 2] = completed;

            sheet2.Cells[3, 1] = "Pending";
            sheet2.Cells[3, 2] = pending;

            sheet2.Cells[4, 1] = "Cancelled";
            sheet2.Cells[4, 2] = cancelled;

            // CREATE CHART
            Excel.ChartObjects charts =
                (Excel.ChartObjects)sheet2.ChartObjects();

            Excel.ChartObject chartObj =
                charts.Add(100, 50, 500, 300);

            Excel.Chart chart = chartObj.Chart;

            Excel.Range chartRange =
                sheet2.Range["A1", "B4"];

            chart.SetSourceData(chartRange);

            chart.ChartType = Excel.XlChartType.xlPie;

            chart.HasTitle = true;
            chart.ChartTitle.Text = "Appointment Status Overview";

            string path = Environment.GetFolderPath(Environment.SpecialFolder.Desktop)
                          + "\\Appointment_Report.xlsx";

            workbook.SaveAs(path);
            workbook.Close();
            excel.Quit();

            Marshal.ReleaseComObject(sheet1);
            Marshal.ReleaseComObject(sheet2);
            Marshal.ReleaseComObject(workbook);
            Marshal.ReleaseComObject(excel);

            MessageBox.Show("Appointment report exported successfully!");
        }

        // ================= EXPORT PATIENTS =================
        private void ExportPatients_Click(object sender, RoutedEventArgs e)
        {
            Excel.Application excel = new Excel.Application();
            Excel.Workbook workbook = excel.Workbooks.Add();
            Excel.Worksheet sheet1 = workbook.Sheets[1];

            sheet1.Name = "Patients";

            sheet1.Cells[2, 1] = "PATIENT REPORT";

            // HEADERS
            sheet1.Cells[4, 1] = "ID";
            sheet1.Cells[4, 2] = "Full Name";
            sheet1.Cells[4, 3] = "Age";
            sheet1.Cells[4, 4] = "Gender";
            sheet1.Cells[4, 5] = "Contact";

            int row = 5;

            foreach (PatientReport item in dgPatients.Items)
            {
                if (item == null) continue;

                sheet1.Cells[row, 1] = item.PatientId;
                sheet1.Cells[row, 2] = item.FullName;
                sheet1.Cells[row, 3] = item.Age;
                sheet1.Cells[row, 4] = item.Gender;
                sheet1.Cells[row, 5] = item.ContactNumber;

                row++;
            }

            // SIGNATURES
            sheet1.Cells[row + 2, 4] = "Prepared by:";
            sheet1.Cells[row + 3, 4] = "Admin";

            sheet1.Cells[row + 2, 5] = "Approved by:";
            sheet1.Cells[row + 3, 5] = "____________";

            // FORMAT
            FormatWorksheet(sheet1, 5, row);

            // GRAPH
            Excel.Worksheet sheet2 = workbook.Sheets.Add();
            sheet2.Name = "Graph";

            Excel.ChartObjects charts = (Excel.ChartObjects)sheet2.ChartObjects();
            Excel.ChartObject chartObj = charts.Add(60, 40, 700, 400);

            Excel.Chart chart = chartObj.Chart;

            Excel.Range range = sheet1.Range["C4", "C" + (row - 1)];

            chart.SetSourceData(range);
            chart.ChartType = Excel.XlChartType.xlColumnClustered;
            chart.HasTitle = true;
            chart.ChartTitle.Text = "Patient Age Distribution";
            chart.ApplyLayout(4);

            string path = Environment.GetFolderPath(Environment.SpecialFolder.Desktop)
                          + "\\Patient_Report.xlsx";

            workbook.SaveAs(path);
            workbook.Close();
            excel.Quit();

            Marshal.ReleaseComObject(sheet1);
            Marshal.ReleaseComObject(sheet2);
            Marshal.ReleaseComObject(workbook);
            Marshal.ReleaseComObject(excel);

            MessageBox.Show("Patient report exported successfully!");
        }

        // ================= EXPORT PAYMENTS =================
        private void ExportPayments_Click(object sender, RoutedEventArgs e)
        {
            Excel.Application excel = new Excel.Application();
            Excel.Workbook workbook = excel.Workbooks.Add();
            Excel.Worksheet sheet1 = workbook.Sheets[1];

            sheet1.Name = "Payments";

            sheet1.Cells[2, 1] = "PAYMENT REPORT";

            // HEADERS
            sheet1.Cells[4, 1] = "ID";
            sheet1.Cells[4, 2] = "Patient";
            sheet1.Cells[4, 3] = "Service";
            sheet1.Cells[4, 4] = "Amount";
            sheet1.Cells[4, 5] = "Date";

            int row = 5;

            foreach (PaymentReport item in dgPayments.Items)
            {
                if (item == null) continue;

                sheet1.Cells[row, 1] = item.PaymentId;
                sheet1.Cells[row, 2] = item.PatientName;
                sheet1.Cells[row, 3] = item.Service;
                sheet1.Cells[row, 4] = item.Amount;
                sheet1.Cells[row, 5] = item.PaymentDate;

                row++;
            }

            // SIGNATURES
            sheet1.Cells[row + 2, 4] = "Prepared by:";
            sheet1.Cells[row + 3, 4] = "Admin";

            sheet1.Cells[row + 2, 5] = "Approved by:";
            sheet1.Cells[row + 3, 5] = "____________";

            // FORMAT
            FormatWorksheet(sheet1, 5, row);

            // GRAPH
            Excel.Worksheet sheet2 = workbook.Sheets.Add();
            sheet2.Name = "Graph";

            Excel.ChartObjects charts = (Excel.ChartObjects)sheet2.ChartObjects();
            Excel.ChartObject chartObj = charts.Add(60, 40, 700, 400);

            Excel.Chart chart = chartObj.Chart;

            Excel.Range range = sheet1.Range["D4", "D" + (row - 1)];

            chart.SetSourceData(range);
            chart.ChartType = Excel.XlChartType.xlLineMarkers;
            chart.HasTitle = true;
            chart.ChartTitle.Text = "Payment Amount Overview";
            chart.ApplyLayout(5);

            string path = Environment.GetFolderPath(Environment.SpecialFolder.Desktop)
                          + "\\Payment_Report.xlsx";

            workbook.SaveAs(path);
            workbook.Close();
            excel.Quit();

            Marshal.ReleaseComObject(sheet1);
            Marshal.ReleaseComObject(sheet2);
            Marshal.ReleaseComObject(workbook);
            Marshal.ReleaseComObject(excel);

            MessageBox.Show("Payment report exported successfully!");
        }

        // ================= MODELS =================
        public class AppointmentReport
        {
            public string AppointmentId { get; set; }
            public string PatientName { get; set; }
            public string Service { get; set; }
            public string Dentist { get; set; }
            public string Date { get; set; }
            public string Status { get; set; }
        }

        public class PatientReport
        {
            public string PatientId { get; set; }
            public string FullName { get; set; }
            public string Age { get; set; }
            public string Gender { get; set; }
            public string ContactNumber { get; set; }
        }

        public class PaymentReport
        {
            public string PaymentId { get; set; }
            public string PatientName { get; set; }
            public string Service { get; set; }
            public string Amount { get; set; }
            public string PaymentDate { get; set; }
        }
    }
}