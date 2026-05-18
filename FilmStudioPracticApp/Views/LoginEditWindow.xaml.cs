using System;
using System.Windows;
using System.Windows.Controls;
using Microsoft.Data.SqlClient;
using System.Linq;

namespace FilmStudioPracticApp.Views
{
    public partial class LoginEditWindow : Window
    {
        private readonly int? _loginId;
        private readonly string _connStr = DataAccess.DatabaseContext.ConnectionString;

        public LoginEditWindow(int? loginId = null)
        {
            InitializeComponent();
            _loginId = loginId;
            if (_loginId.HasValue)
            {
                LoadLogin();
                txtPassword.Password = "********";
            }
            else
            {
                btnDelete.Visibility = Visibility.Collapsed;
            }
        }

        private void LoadLogin()
        {
            using (SqlConnection conn = new SqlConnection(_connStr))
            {
                conn.Open();
                string q = "SELECT login_name, role " +
                    "FROM logins " +
                    "WHERE id_login=@id";
                SqlCommand cmd = new SqlCommand(q, conn);
                cmd.Parameters.AddWithValue("@id", _loginId);
                using (var reader = cmd.ExecuteReader())
                {
                    if (reader.Read())
                    {
                        txtLoginName.Text = reader.GetString(0);
                        string role = reader.GetString(1);
                        cmbRole.Visibility = Visibility.Collapsed;
                        lblRole.Visibility = Visibility.Collapsed;
                        lblRoleView.Visibility = Visibility.Visible;
                        lblRoleView.Text = $"Роль: {role}";
                    }
                }
            }
        }

        private void BtnSave_Click(object sender, RoutedEventArgs e)
        {
            if (string.IsNullOrWhiteSpace(txtLoginName.Text))
            {
                MessageBox.Show("Заполните логин");
                return;
            }

            string role = "";
            if (!_loginId.HasValue)
            {
                if (cmbRole.SelectedItem == null)
                {
                    MessageBox.Show("Выберите роль");
                    return;
                }
                role = ((ComboBoxItem)cmbRole.SelectedItem).Content.ToString();

                if (string.IsNullOrWhiteSpace(txtPassword.Password))
                {
                    MessageBox.Show("Заполните пароль");
                    return;
                }
                if (!ValidatePassword(txtPassword.Password))
                {
                    MessageBox.Show("Пароль не соответствует требованиям:\n" +
                                    "- Минимум 6 символов\n" +
                                    "- Минимум 1 прописная буква\n" +
                                    "- Минимум 1 цифра\n" +
                                    "- Минимум один символ из набора: ! @ # $ % ^.");
                    return;
                }
            }
            else
            {
                if (txtPassword.Password != "********")
                {
                    if (string.IsNullOrWhiteSpace(txtPassword.Password))
                    {
                        MessageBox.Show("Пароль не может быть пустым");
                        return;
                    }
                    if (!ValidatePassword(txtPassword.Password))
                    {
                        MessageBox.Show("Пароль не соответствует требованиям:\n" +
                                        "- Минимум 6 символов\n" +
                                        "- Минимум 1 прописная буква\n" +
                                        "- Минимум 1 цифра\n" +
                                        "- Минимум один символ из набора: ! @ # $ % ^.");
                        return;
                    }
                }
            }

            try
            {
                using (SqlConnection conn = new SqlConnection(_connStr))
                {
                    conn.Open();
                    SqlCommand cmd;
                    if (_loginId.HasValue)
                    {
                        if (txtPassword.Password != "********")
                        {
                            cmd = new SqlCommand("UPDATE logins " +
                                "SET login_name=@ln, pass=@ps " +
                                "WHERE id_login=@id", conn);
                            cmd.Parameters.AddWithValue("@ps", txtPassword.Password);
                        }
                        else
                        {
                            cmd = new SqlCommand("UPDATE logins " +
                                "SET login_name=@ln " +
                                "WHERE id_login=@id", conn);
                        }
                        cmd.Parameters.AddWithValue("@id", _loginId);
                    }
                    else
                    {
                        cmd = new SqlCommand("INSERT INTO logins " +
                            "(login_name, pass, role) " +
                            "VALUES (@ln, @ps, @rl)", conn);
                        cmd.Parameters.AddWithValue("@ps", txtPassword.Password);
                        cmd.Parameters.AddWithValue("@rl", role);
                    }
                    cmd.Parameters.AddWithValue("@ln", txtLoginName.Text.Trim());
                    cmd.ExecuteNonQuery();

                    if (!_loginId.HasValue)
                    {
                        if (role == "клиент")
                        {
                            SqlCommand ins = new SqlCommand("INSERT INTO client " +
                                "(lastname_client, name_client, login_name) " +
                                "VALUES ('Новый', 'Клиент', @ln)", conn);
                            ins.Parameters.AddWithValue("@ln", txtLoginName.Text.Trim());
                            ins.ExecuteNonQuery();
                        }
                        else if (role == "кассир")
                        {
                            SqlCommand ins = new SqlCommand("INSERT INTO cashier " +
                                "(lastname_cashier, name_cashier, date_of_employment_cashier, login_name) " +
                                "VALUES ('Новый', 'Кассир', GETDATE(), @ln)", conn);
                            ins.Parameters.AddWithValue("@ln", txtLoginName.Text.Trim());
                            ins.ExecuteNonQuery();
                        }
                    }
                }
                DialogResult = true;
            }
            catch (Exception ex) { MessageBox.Show("Ошибка: " + ex.Message); }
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


        private void BtnDelete_Click(object sender, RoutedEventArgs e)
        {
            if (_loginId == null) return;
            if (MessageBox.Show("Удалить учётную запись?", "Подтверждение", 
                MessageBoxButton.YesNo) == MessageBoxResult.No) return;

            try
            {
                using (SqlConnection conn = new SqlConnection(_connStr))
                {
                    conn.Open();
                    SqlCommand cmd = new SqlCommand("DELETE FROM logins " +
                        "WHERE id_login=@id", conn);
                    cmd.Parameters.AddWithValue("@id", _loginId);
                    cmd.ExecuteNonQuery();
                }
                DialogResult = true;
            }
            catch (Exception ex) { MessageBox.Show("Ошибка: " + ex.Message); }
        }
    }
}