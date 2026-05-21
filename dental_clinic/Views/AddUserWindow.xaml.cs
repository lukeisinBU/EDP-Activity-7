using dental_clinic.Database;
using MySql.Data.MySqlClient;
using System.Windows;

namespace dental_clinic.Views
{
    public partial class AddUserWindow : Window
    {
        public AddUserWindow()
        {
            InitializeComponent();
        }

        // ================= SAVE ACCOUNT =================
        private void BtnSave_Click(object sender, RoutedEventArgs e)
        {
            string fullname =
                txtFullName.Text.Trim();

            string email =
                txtEmail.Text.Trim();

            string password =
                txtPassword.Password.Trim();

            string hint =
                txtHint.Text.Trim();

            // ================= VALIDATION =================
            if (fullname == "" ||
                email == "" ||
                password == "" ||
                hint == "")
            {
                MessageBox.Show(
                    "Please complete all fields.");

                return;
            }

            // ================= PASSWORD LENGTH =================
            if (password.Length < 8)
            {
                MessageBox.Show(
                    "Password must be at least 8 characters.");

                return;
            }

            using (MySqlConnection conn =
                DbConnection.GetConnection())
            {
                conn.Open();

                // ================= INSERT USER =================
                string query =
                    @"INSERT INTO users
                    (fullname,email,password,status,hint)

                    VALUES

                    (@fullname,@email,@password,
                     'Active',@hint)";

                MySqlCommand cmd =
                    new MySqlCommand(query, conn);

                cmd.Parameters.AddWithValue(
                    "@fullname", fullname);

                cmd.Parameters.AddWithValue(
                    "@email", email);

                cmd.Parameters.AddWithValue(
                    "@password", password);

                cmd.Parameters.AddWithValue(
                    "@hint", hint);

                int result =
                    cmd.ExecuteNonQuery();

                // ================= SUCCESS =================
                if (result > 0)
                {
                    MessageBox.Show(
                        "Account added successfully!");

                    UsersWindow users =
                        new UsersWindow();

                    users.Show();

                    this.Close();
                }
                else
                {
                    MessageBox.Show(
                        "Failed to save account!");
                }
            }
        }
    }
}