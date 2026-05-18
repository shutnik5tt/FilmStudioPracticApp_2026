using System;
using System.Data;
using System.Linq;
using System.Windows;
using System.Windows.Controls;
using Microsoft.Data.SqlClient;

namespace FilmStudioPracticApp.Views
{
    public partial class CashierEditWindow : Window
    {
        private readonly int? _cashierId;
        private readonly string _connStr = DataAccess.DatabaseContext.ConnectionString;

        public CashierEditWindow(int? cashierId = null)
        {
            InitializeComponent();
            _cashierId = cashierId;

            var txtLogin = cmbLogin.Template.FindName("PART_EditableTextBox", cmbLogin) as TextBox;
            if (txtLogin != null)
                txtLogin.TextChanged += (s, e) => FilterLoginCombo();

            if (_cashierId.HasValue)
            {
                LoadCashier();
            }
            else
            {
                LoadFullLoginList();

                var btnDemote = FindName("BtnDemote") as Button;
                if (btnDemote != null)
                    btnDemote.Visibility = Visibility.Collapsed;

                var btnDelete = FindName("BtnDelete") as Button;
                if (btnDelete != null)
                    btnDelete.Visibility = Visibility.Collapsed;
            }
        }

        private void LoadCashier()
        {
            using (SqlConnection conn = new SqlConnection(_connStr))
            {
                conn.Open();
                string q = "SELECT lastname_cashier, " +
                        "name_cashier, " +
                        "middlename_cashier, " +
                        "date_of_employment_cashier, " +
                        "login_name " +
                    "FROM cashier " +
                    "WHERE ID_cashier=@id";
                SqlCommand cmd = new SqlCommand(q, conn);
                cmd.Parameters.AddWithValue("@id", _cashierId);
                using (var reader = cmd.ExecuteReader())
                {
                    if (reader.Read())
                    {
                        txtLastName.Text = reader.GetString(0);
                        txtFirstName.Text = reader.GetString(1);
                        txtMiddleName.Text = reader.IsDBNull(2) ? "" : reader.GetString(2);
                        dpEmployment.SelectedDate = reader.GetDateTime(3);
                        string login = reader.GetString(4);
                        reader.Close();
                        LoadFullLoginList();
                        cmbLogin.SelectedValue = login;
                    }
                }
            }
        }

        private void LoadFullLoginList()
        {
            using (SqlConnection conn = new SqlConnection(_connStr))
            {
                conn.Open();
                string q = "SELECT login_name, login_name AS Display " +
                    "FROM logins " +
                    "WHERE role = 'кассир'";

                SqlDataAdapter da = new SqlDataAdapter(q, conn);
                DataTable dt = new DataTable();
                da.Fill(dt);

                cmbLogin.ItemsSource = dt.DefaultView;
                cmbLogin.SelectedValuePath = "login_name";
                cmbLogin.DisplayMemberPath = "Display";
                cmbLogin.IsEnabled = true;
            }
        }

        private void FilterLoginCombo()
        {
            string f = cmbLogin.Text ?? "";
            object sel = cmbLogin.SelectedValue;

            using (SqlConnection conn = new SqlConnection(_connStr))
            {
                conn.Open();
                string q = "SELECT login_name, login_name AS Display " +
                    "FROM logins " +
                    "WHERE role = 'кассир'";

                if (!string.IsNullOrWhiteSpace(f))
                    q += " AND login_name LIKE '%'+@f+'%'";

                SqlDataAdapter da = new SqlDataAdapter(q, conn);
                if (!string.IsNullOrWhiteSpace(f))
                    da.SelectCommand.Parameters.AddWithValue("@f", f);

                DataTable dt = new DataTable();
                da.Fill(dt);

                cmbLogin.ItemsSource = dt.DefaultView;
                cmbLogin.SelectedValuePath = "login_name";
                cmbLogin.DisplayMemberPath = "Display";

                if (sel != null && dt.AsEnumerable().Any(r => 
                r.Field<string>("login_name") == sel.ToString()))
                    cmbLogin.SelectedValue = sel;
                else
                    cmbLogin.Text = f;
            }
        }

        private void BtnSave_Click(object sender, RoutedEventArgs e)
        {
            if (string.IsNullOrWhiteSpace(txtLastName.Text) || 
                string.IsNullOrWhiteSpace(txtFirstName.Text) ||
                dpEmployment.SelectedDate == null || cmbLogin.SelectedValue == null)
            {
                MessageBox.Show("Заполните все обязательные поля");
                return;
            }

            string selectedLogin = cmbLogin.SelectedValue.ToString();

            try
            {
                using (SqlConnection conn = new SqlConnection(_connStr))
                {
                    conn.Open();

                    string checkQuery = "SELECT COUNT(*) " +
                        "FROM cashier " +
                        "WHERE login_name = @log";
                    if (_cashierId.HasValue)
                        checkQuery += " AND ID_cashier != @id";

                    SqlCommand checkCmd = new SqlCommand(checkQuery, conn);
                    checkCmd.Parameters.AddWithValue("@log", selectedLogin);
                    if (_cashierId.HasValue)
                        checkCmd.Parameters.AddWithValue("@id", _cashierId.Value);

                    int existingCount = (int)checkCmd.ExecuteScalar();

                    if (existingCount > 0)
                    {
                        MessageBox.Show($"Кассир с логином '{selectedLogin}' уже существует.");
                        return;
                    }

                    SqlCommand cmd;
                    if (_cashierId.HasValue)
                    {
                        cmd = new SqlCommand("UPDATE cashier " +
                            "SET lastname_cashier=@ln, " +
                                "name_cashier=@fn, " +
                                "middlename_cashier=@mn, " +
                                "date_of_employment_cashier=@doe, " +
                                "login_name=@log " +
                            "WHERE ID_cashier=@id", conn);
                        cmd.Parameters.AddWithValue("@id", _cashierId);
                    }
                    else
                    {
                        cmd = new SqlCommand("INSERT INTO cashier (" +
                                "lastname_cashier, " +
                                "name_cashier, " +
                                "middlename_cashier, " +
                                "date_of_employment_cashier, " +
                                "login_name) " +
                            "VALUES (@ln, @fn, @mn, @doe, @log)", conn);
                    }

                    cmd.Parameters.AddWithValue("@ln", txtLastName.Text.Trim());
                    cmd.Parameters.AddWithValue("@fn", txtFirstName.Text.Trim());
                    cmd.Parameters.AddWithValue("@mn", string.IsNullOrWhiteSpace(txtMiddleName.Text) ? 
                        DBNull.Value : txtMiddleName.Text.Trim());
                    cmd.Parameters.AddWithValue("@doe", dpEmployment.SelectedDate.Value);
                    cmd.Parameters.AddWithValue("@log", selectedLogin);
                    cmd.ExecuteNonQuery();
                }
                DialogResult = true;
            }
            catch (Exception ex) { MessageBox.Show("Ошибка: " + ex.Message); }
        }

        private void BtnDemote_Click(object sender, RoutedEventArgs e)
        {
            if (_cashierId == null || cmbLogin.SelectedValue == null) return;

            int ticketCount = 0;
            using (SqlConnection conn = new SqlConnection(_connStr))
            {
                conn.Open();
                SqlCommand cmd = new SqlCommand("SELECT COUNT(*) " +
                    "FROM ticket " +
                    "WHERE ID_cashier=@id", conn);
                cmd.Parameters.AddWithValue("@id", _cashierId);
                ticketCount = (int)cmd.ExecuteScalar();
            }

            if (ticketCount > 0)
            {
                MessageBoxResult warnResult = MessageBox.Show(
                    $"У кассира есть {ticketCount} билет(ов). " +
                    $"При понижении до клиента история продаж будет очищена " +
                    $"(ID кассира в билетах станет NULL). Продолжить?",
                    "Предупреждение", MessageBoxButton.YesNo, MessageBoxImage.Warning);

                if (warnResult == MessageBoxResult.No) return;
            }

            if (MessageBox.Show("Сделать кассира клиентом? Запись кассира будет удалена.", 
                "Подтверждение", MessageBoxButton.YesNo) == MessageBoxResult.No) return;

            try
            {
                using (SqlConnection conn = new SqlConnection(_connStr))
                {
                    conn.Open();
                    SqlTransaction trans = conn.BeginTransaction();
                    try
                    {
                        new SqlCommand("UPDATE ticket " +
                            "SET ID_cashier=NULL " +
                            "WHERE ID_cashier=@id", conn, trans)
                        { Parameters = { new SqlParameter("@id", _cashierId) } }.ExecuteNonQuery();

                        new SqlCommand("UPDATE logins " +
                            "SET role='клиент' " +
                            "WHERE login_name=@log", conn, trans)
                        { Parameters = { new SqlParameter("@log", 
                        cmbLogin.SelectedValue.ToString()) } }.ExecuteNonQuery();

                        new SqlCommand("INSERT INTO client (lastname_client, " +
                                "name_client, " +
                                "middlename_client, " +
                                "login_name) " +
                            "SELECT lastname_cashier, " +
                                "name_cashier, " +
                                "middlename_cashier, " +
                                "login_name " +
                            "FROM cashier " +
                            "WHERE ID_cashier=@id", conn, trans)
                        { Parameters = { new SqlParameter("@id", _cashierId) } }.ExecuteNonQuery();

                        new SqlCommand("DELETE FROM cashier " +
                            "WHERE ID_cashier=@id", conn, trans)
                        { Parameters = { new SqlParameter("@id", _cashierId) } }.ExecuteNonQuery();

                        trans.Commit();
                        DialogResult = true;
                    }
                    catch { trans.Rollback(); throw; }
                }
            }
            catch (Exception ex) { MessageBox.Show("Ошибка: " + ex.Message); }
        }

        private void BtnDelete_Click(object sender, RoutedEventArgs e)
        {
            if (_cashierId == null) return;
            if (MessageBox.Show("Удалить кассира?", "Подтверждение", 
                MessageBoxButton.YesNo) == MessageBoxResult.No) return;

            try
            {
                using (SqlConnection conn = new SqlConnection(_connStr))
                {
                    conn.Open();
                    SqlCommand cmd = new SqlCommand("DELETE FROM cashier " +
                        "WHERE ID_cashier=@id", conn);
                    cmd.Parameters.AddWithValue("@id", _cashierId);
                    cmd.ExecuteNonQuery();
                }
                DialogResult = true;
            }
            catch (Exception ex) { MessageBox.Show("Ошибка: " + ex.Message); }
        }
    }
}