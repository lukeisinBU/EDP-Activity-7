using dental_clinic.Services;
using System.Collections.Generic;
using System.Windows;

namespace dental_clinic.Views
{
    public partial class DashboardWindow : Window
    {
        public DashboardWindow()
        {
            InitializeComponent();

            LoadWelcomeMessage();

            LoadScheduledPatients();
        }
        private void Users_Click(object sender, RoutedEventArgs e)
        {
            UsersWindow users =
                new UsersWindow();

            users.Show();

            this.Close();
        }

        private void LoadWelcomeMessage()
        {
            txtWelcome.Text =
                "Welcome, " + UserSession.Email;
        }

        private void LoadScheduledPatients()
        {
            List<PatientSchedule> schedules =
                new List<PatientSchedule>()
            {
                new PatientSchedule()
                {
                    Patient = "Owhie Lumbang",
                    Service = "Tooth Extraction",
                    Dentist = "Dr. Taylor Swift"
                },

                new PatientSchedule()
                {
                    Patient = "Gail Escalora",
                    Service = "Teeth Cleaning",
                    Dentist = "Dr. Taylor Swift"
                },

                new PatientSchedule()
                {
                    Patient = "Francis Babol",
                    Service = "Dental Filling",
                    Dentist = "Dr. Taylor Swift"
                }
            };

            dgPatients.ItemsSource = schedules;
        }

        private void Reports_Click(object sender, RoutedEventArgs e)
        {
            ReportsWindow reports = new ReportsWindow();
            reports.Show();
            this.Close();
        }

        private void BtnLogout_Click(object sender,
                                     RoutedEventArgs e)
        {
            UserSession.UserId = null;
            UserSession.Email = null;

            LoginWindow login =
                new LoginWindow();

            login.Show();

            this.Close();
        }

        private void dgPatients_SelectionChanged(object sender, System.Windows.Controls.SelectionChangedEventArgs e)
        {

        }
    }

    public class PatientSchedule
    {
        public string Patient { get; set; }

        public string Service { get; set; }

        public string Dentist { get; set; }
    }
}