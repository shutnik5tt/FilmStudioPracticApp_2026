using Microsoft.Data.SqlClient;
using System.Windows;

namespace FilmStudioPracticApp.Views
{
    public partial class LoginWindow : Window
    {
        private string connectionString = @"Server=XYZ\SQLEXPRESS;
            Database=film studio;Trusted_Connection=True;TrustServerCertificate=True;";

        public LoginWindow()
        {
            InitializeComponent();
        }

        private void BtnLogin_Click(object sender, RoutedEventArgs e)
        {
            string login = txtLogin.Text.Trim();
            string password = txtPassword.Password;

            using (SqlConnection conn = new SqlConnection(connectionString))
            {
                try
                {
                    conn.Open();
                    string query = "SELECT role " +
                        "FROM logins " +
                        "WHERE login_name = @log AND pass = @pass";
                    SqlCommand cmd = new SqlCommand(query, conn);
                    cmd.Parameters.AddWithValue("@log", login);
                    cmd.Parameters.AddWithValue("@pass", password);

                    var role = cmd.ExecuteScalar();

                    if (role != null)
                    {
                        MainWindow main = new MainWindow(role.ToString(), login);
                        main.Show();
                        this.Close();
                    }
                    else
                    {
                        MessageBox.Show("Неверный логин или пароль");
                    }
                }
                catch (System.Exception ex)
                {
                    MessageBox.Show("Ошибка БД: " + ex.Message);
                }
            }
        }

        private void BtnRegister_Click(object sender, RoutedEventArgs e)
        {
            RegistrationWindow reg = new RegistrationWindow();
            reg.Show();
            this.Close();
        }
    }
}