using System;
using System.Linq;
using System.Transactions;
using System.Windows;
using Microsoft.Data.SqlClient;

namespace FilmStudioPracticApp.Views
{
    public partial class RegistrationWindow : Window
    {
        private string connectionString = @"Server=XYZ\SQLEXPRESS;
            Database=film studio;Trusted_Connection=True;TrustServerCertificate=True;";

        public RegistrationWindow()
        {
            InitializeComponent();
        }

        private void BtnConfirmReg_Click(object sender, RoutedEventArgs e)
        {
            if (string.IsNullOrWhiteSpace(txtLastName.Text) ||
                string.IsNullOrWhiteSpace(txtFirstName.Text) ||
                string.IsNullOrWhiteSpace(txtRegLogin.Text) ||
                string.IsNullOrWhiteSpace(txtRegPass.Password) ||
                string.IsNullOrWhiteSpace(txtConfirmPass.Password))
            {
                MessageBox.Show("Заполнените все обязательные поля (*)");
                return;
            }

            string pass = txtRegPass.Password;
            if (!ValidatePassword(pass))
            {
                MessageBox.Show("Пароль не соответствует требованиям:\n" +
                                "- Минимум 6 символов\n" +
                                "- Минимум 1 прописная буква\n" +
                                "- Минимум 1 цифра\n" +
                                "- Минимум один символ из набора: ! @ # $ % ^. ");
                return;
            }

            if (pass != txtConfirmPass.Password)
            {
                MessageBox.Show("Пароли не совпадают");
                return;
            }

            using (SqlConnection conn = new SqlConnection(connectionString))
            {
                try
                {
                    conn.Open();
                    SqlTransaction transaction = conn.BeginTransaction();

                    try
                    {
                        string loginQuery = "INSERT INTO logins (login_name, pass, role) " +
                                            "VALUES (@log, @pass, 'клиент')";
                        SqlCommand cmdLog = new SqlCommand(loginQuery, conn, transaction);
                        cmdLog.Parameters.AddWithValue("@log", txtRegLogin.Text.Trim());
                        cmdLog.Parameters.AddWithValue("@pass", pass);
                        cmdLog.ExecuteNonQuery();

                        string clientQuery = "INSERT INTO client (lastname_client," +
                                                "name_client, middlename_client, login_name)" +
                                                "VALUES (@ln, @fn, @mn, @log)";
                        SqlCommand cmdCli = new SqlCommand(clientQuery, conn, transaction);
                        cmdCli.Parameters.AddWithValue("@ln", txtLastName.Text.Trim());
                        cmdCli.Parameters.AddWithValue("@fn", txtFirstName.Text.Trim());
                        cmdCli.Parameters.AddWithValue("@mn", string.IsNullOrWhiteSpace(
                            txtMiddleName.Text) ? (object)DBNull.Value : txtMiddleName.Text.Trim());
                        cmdCli.Parameters.AddWithValue("@log", txtRegLogin.Text.Trim());
                        cmdCli.ExecuteNonQuery();

                        transaction.Commit();
                        MessageBox.Show("Аккаунт зарегистрирован");
                        BtnBack_Click(null, null);
                    }
                    catch (Exception ex)
                    {
                        transaction.Rollback();
                        MessageBox.Show("Ошибка при регистрации: " + ex.Message);
                    }
                }
                catch (Exception ex)
                {
                    MessageBox.Show("Ошибка подключения к БД: " + ex.Message);
                }
            }
        }

        private bool ValidatePassword(string password)
        {
            if (string.IsNullOrEmpty(password) || password.Length < 6) return false;
            if (!password.Any(char.IsUpper)) return false;
            if (!password.Any(char.IsDigit)) return false;
            string specialChars = "!@#$%^";
            if (!password.Any(ch => specialChars.Contains(ch))) return false;
            return true;
        }

        private void BtnBack_Click(object sender, RoutedEventArgs e)
        {
            LoginWindow log = new LoginWindow();
            log.Show();
            this.Close();
        }
    }
};