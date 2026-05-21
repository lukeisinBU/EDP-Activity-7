using dental_clinic.Database;
using MySql.Data.MySqlClient;
using System.Windows;

namespace dental_clinic.Views
{
    public partial class NewPasswordWindow : Window
    {
        public NewPasswordWindow()
        {
            InitializeComponent();
        }

        private void BtnSaveChanges_Click(object sender, RoutedEventArgs e)
        {
            string email = txtEmail.Text.Trim();

            string newPassword =
                txtNewPassword.Password.Trim();

            string confirmPassword =
                txtConfirmPassword.Password.Trim();

            string hint = txtHint.Text.Trim();

            // ================= PASSWORD MATCH CHECK =================
            if (newPassword != confirmPassword)
            {
                MessageBox.Show(
                    "Passwords do not match!",
                    "Error",
                    MessageBoxButton.OK,
                    MessageBoxImage.Error);

                return;
            }

            // ================= PASSWORD LENGTH CHECK =================
            if (newPassword.Length < 8)
            {
                MessageBox.Show(
                    "Password must be at least 8 characters!",
                    "Error",
                    MessageBoxButton.OK,
                    MessageBoxImage.Warning);

                return;
            }

            using (MySqlConnection conn =
                DbConnection.GetConnection())
            {
                conn.Open();

                // ================= VERIFY EMAIL + HINT =================
                string verifyQuery =
                    @"SELECT * FROM users
                      WHERE email=@email
                      AND hint=@hint";

                MySqlCommand verifyCmd =
                    new MySqlCommand(verifyQuery, conn);

                verifyCmd.Parameters.AddWithValue(
                    "@email", email);

                verifyCmd.Parameters.AddWithValue(
                    "@hint", hint);

                MySqlDataReader reader =
                    verifyCmd.ExecuteReader();

                // ================= IF NO MATCH =================
                if (!reader.HasRows)
                {
                    reader.Close();

                    MessageBox.Show(
                        "Incorrect email or hint!",
                        "Error",
                        MessageBoxButton.OK,
                        MessageBoxImage.Error);

                    return;
                }

                reader.Close();

                // ================= UPDATE PASSWORD =================
                string updateQuery =
                    @"UPDATE users
                      SET password=@password
                      WHERE email=@email";

                MySqlCommand updateCmd =
                    new MySqlCommand(updateQuery, conn);

                updateCmd.Parameters.AddWithValue(
                    "@password", newPassword);

                updateCmd.Parameters.AddWithValue(
                    "@email", email);

                int result = updateCmd.ExecuteNonQuery();

                // ================= SUCCESS =================
                if (result > 0)
                {
                    MessageBox.Show(
                        "Password Updated Successfully!",
                        "Success",
                        MessageBoxButton.OK,
                        MessageBoxImage.Information);

                    LoginWindow login =
                        new LoginWindow();

                    login.Show();

                    this.Close();
                }
                else
                {
                    MessageBox.Show(
                        "Failed to update password!",
                        "Error",
                        MessageBoxButton.OK,
                        MessageBoxImage.Error);
                }
            }
        }
    }
}