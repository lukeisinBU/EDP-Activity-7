using dental_clinic.Database;
using MySql.Data.MySqlClient;
using System.Windows;

namespace dental_clinic.Views
{
    public partial class EditUserWindow : Window
    {
        private string userId;

        public EditUserWindow(string id)
        {
            InitializeComponent();

            userId = id;

            LoadUserData();
        }

        // ================= LOAD USER =================
        private void LoadUserData()
        {
            using (MySqlConnection conn =
                DbConnection.GetConnection())
            {
                conn.Open();

                string query =
                    @"SELECT * FROM users
                      WHERE user_id=@id";

                MySqlCommand cmd =
                    new MySqlCommand(query, conn);

                cmd.Parameters.AddWithValue(
                    "@id", userId);

                MySqlDataReader reader =
                    cmd.ExecuteReader();

                if (reader.Read())
                {
                    txtFullName.Text =
                        reader["fullname"].ToString();

                    txtEmail.Text =
                        reader["email"].ToString();

                    txtPassword.Password =
                        reader["password"].ToString();
                }
            }
        }

        // ================= UPDATE USER =================
        private void BtnUpdate_Click(object sender, RoutedEventArgs e)
        {
            string fullname =
                txtFullName.Text.Trim();

            string email =
                txtEmail.Text.Trim();

            string password =
                txtPassword.Password.Trim();

            using (MySqlConnection conn =
                DbConnection.GetConnection())
            {
                conn.Open();

                string query =
                    @"UPDATE users
                      SET fullname=@fullname,
                          email=@email,
                          password=@password
                      WHERE user_id=@id";

                MySqlCommand cmd =
                    new MySqlCommand(query, conn);

                cmd.Parameters.AddWithValue(
                    "@fullname", fullname);

                cmd.Parameters.AddWithValue(
                    "@email", email);

                cmd.Parameters.AddWithValue(
                    "@password", password);

                cmd.Parameters.AddWithValue(
                    "@id", userId);

                int result =
                    cmd.ExecuteNonQuery();

                if (result > 0)
                {
                    MessageBox.Show(
                        "Account updated successfully!");

                    UsersWindow users =
                        new UsersWindow();

                    users.Show();

                    this.Close();
                }
                else
                {
                    MessageBox.Show(
                        "Failed to update account!");
                }
            }
        }
    }
}