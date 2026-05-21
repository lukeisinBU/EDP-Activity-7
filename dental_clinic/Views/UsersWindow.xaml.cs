using dental_clinic.Database;
using MySql.Data.MySqlClient;
using System.Collections.Generic;
using System.Windows;
using System.Windows.Controls;

namespace dental_clinic.Views
{
    public partial class UsersWindow : Window
    {
        public UsersWindow()
        {
            InitializeComponent();

            LoadUsers();
        }

        // ================= LOAD USERS =================
        private void LoadUsers(string search = "")
        {
            List<UserModel> list =
                new List<UserModel>();

            using (MySqlConnection conn =
                DbConnection.GetConnection())
            {
                conn.Open();

                string query =
                    @"SELECT * FROM users
                      WHERE fullname LIKE @search
                      OR email LIKE @search";

                MySqlCommand cmd =
                    new MySqlCommand(query, conn);

                cmd.Parameters.AddWithValue(
                    "@search",
                    "%" + search + "%");

                MySqlDataReader reader =
                    cmd.ExecuteReader();

                while (reader.Read())
                {
                    list.Add(new UserModel()
                    {
                        UserId = reader["user_id"].ToString(),
                        FullName = reader["fullname"].ToString(),
                        Email = reader["email"].ToString(),
                        Status = reader["status"].ToString()
                    });
                }
            }

            dgUsers.ItemsSource = list;
        }

        // ================= SEARCH =================
        private void Search_Click(object sender, RoutedEventArgs e)
        {
            LoadUsers(txtSearch.Text.Trim());
        }

        // ================= SEARCH ON-TYPE =================
        private void txtSearch_TextChanged(object sender, TextChangedEventArgs e)
        {
            // Live filter as the user types
            LoadUsers(txtSearch.Text.Trim());
        }

        // ================= DASHBOARD =================
        private void Dashboard_Click(object sender, RoutedEventArgs e)
        {
            DashboardWindow dashboard =
                new DashboardWindow();

            dashboard.Show();

            this.Close();
        }

        // ================= REPORTS =================
        private void Reports_Click(object sender, RoutedEventArgs e)
        {
            ReportsWindow reports =
                new ReportsWindow();

            reports.Show();

            this.Close();
        }

        // ================= LOGOUT =================
        private void Logout_Click(object sender, RoutedEventArgs e)
        {
            LoginWindow login =
                new LoginWindow();

            login.Show();

            this.Close();
        }

        // ================= ADD ACCOUNT =================
        private void AddAccount_Click(object sender, RoutedEventArgs e)
        {
            AddUserWindow add =
                new AddUserWindow();

            add.Show();

            this.Close();
        }

        // ================= EDIT =================
        private void Edit_Click(object sender, RoutedEventArgs e)
        {
            Button btn = sender as Button;

            string userId = btn.Tag.ToString();

            EditUserWindow edit =
                new EditUserWindow(userId);

            edit.Show();

            this.Close();
        }

        // ================= TOGGLE STATUS =================
        private void ToggleStatus_Click(object sender, RoutedEventArgs e)
        {
            Button btn = sender as Button;

            string userId = btn.Tag.ToString();

            using (MySqlConnection conn =
                DbConnection.GetConnection())
            {
                conn.Open();

                string query =
                    @"UPDATE users
                      SET status =
                      CASE
                        WHEN status='Active'
                        THEN 'Inactive'
                        ELSE 'Active'
                      END
                      WHERE user_id=@id";

                MySqlCommand cmd =
                    new MySqlCommand(query, conn);

                cmd.Parameters.AddWithValue(
                    "@id", userId);

                cmd.ExecuteNonQuery();
            }

            MessageBox.Show(
                "User status updated!");

            LoadUsers();
        }
    }

    // ================= MODEL =================
    public class UserModel
    {
        public string UserId { get; set; }

        public string FullName { get; set; }

        public string Email { get; set; }

        public string Status { get; set; }
    }
}