using dental_clinic.Services;
using MySql.Data.MySqlClient;
using System.Data.SqlClient;
using System.Windows;

namespace dental_clinic.Views
{
    public partial class LoginWindow : Window
    {
        string connectionString =
            "server=localhost;database=dental_clinic;uid=root;pwd=;";

        public LoginWindow()
        {
            InitializeComponent();
        }

        private void ForgotPassword_Click(object sender, RoutedEventArgs e)
        {
            NewPasswordWindow npw = new NewPasswordWindow();
            npw.Show();
            this.Close();
        }

        private void BtnLogin_Click(object sender, RoutedEventArgs e)
        {
            string email = txtEmail.Text.Trim();
            string password = txtPassword.Password.Trim();

            using (MySqlConnection conn =
                   new MySqlConnection(connectionString))
            {
                conn.Open();

                string query = @"SELECT * FROM users
                                 WHERE email=@email
                                 AND password=@password
                                 AND status='Active'";

                MySqlCommand cmd = new MySqlCommand(query, conn);

                cmd.Parameters.AddWithValue("@email", email);
                cmd.Parameters.AddWithValue("@password", password);

                MySqlDataReader reader = cmd.ExecuteReader();

                if (reader.Read())
                {
                    // SESSION VARIABLES
                    UserSession.UserId =
                        reader["user_id"].ToString();

                    UserSession.Email =
                        reader["email"].ToString();

                    MessageBox.Show("Login Successful!");

                    DashboardWindow dashboard =
                        new DashboardWindow();

                    dashboard.Show();

                    this.Close();
                }
                else
                {
                    MessageBox.Show("Invalid Account");
                }
            }
        }
    }
}