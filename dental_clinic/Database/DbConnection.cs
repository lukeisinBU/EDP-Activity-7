using MySql.Data.MySqlClient;

namespace dental_clinic.Database
{
    public class DbConnection
    {
        private static string connectionString =
            "server=localhost;" +
            "database=dental_clinic;" +
            "uid=root;" +
            "pwd=;";

        public static MySqlConnection GetConnection()
        {
            return new MySqlConnection(connectionString);
        }
    }
}