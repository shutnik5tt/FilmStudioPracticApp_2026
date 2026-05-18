using System;
using System.Data;
using System.Linq;
using System.Windows;
using System.Windows.Controls;
using Microsoft.Data.SqlClient;

namespace FilmStudioPracticApp.Views
{
    public partial class ClientEditWindow : Window
    {
        private readonly int? _clientId;
        private readonly string _connStr = DataAccess.DatabaseContext.ConnectionString;

        public ClientEditWindow(int? clientId = null)
        {
            InitializeComponent();
            _clientId = clientId;

            var txtLogin = cmbLogin.Template.FindName("PART_EditableTextBox", cmbLogin) as TextBox;
            if (txtLogin != null)
                txtLogin.TextChanged += (s, e) => FilterLoginCombo();

            if (_clientId.HasValue)
            {
                LoadClient();
            }
            else
            {
                LoadFullLoginList();

                var btnPromote = FindName("BtnPromote") as Button;
                if (btnPromote != null)
                    btnPromote.Visibility = Visibility.Collapsed;

                var btnDelete = FindName("BtnDelete") as Button;
                if (btnDelete != null)
                    btnDelete.Visibility = Visibility.Collapsed;
            }
        }

        private void LoadClient()
        {
            using (SqlConnection conn = new SqlConnection(_connStr))
            {
                conn.Open();
                string q = "SELECT lastname_client, name_client, middlename_client, login_name " +
                    "FROM client " +
                    "WHERE ID_client=@id";
                SqlCommand cmd = new SqlCommand(q, conn);
                cmd.Parameters.AddWithValue("@id", _clientId);
                using (var reader = cmd.ExecuteReader())
                {
                    if (reader.Read())
                    {
                        txtLastName.Text = reader.GetString(0);
                        txtFirstName.Text = reader.GetString(1);
                        txtMiddleName.Text = reader.IsDBNull(2) ? "" : reader.GetString(2);
                        string login = reader.GetString(3);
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
                    "WHERE role = 'клиент'";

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
                    "WHERE role = 'клиент'";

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
                string.IsNullOrWhiteSpace(txtFirstName.Text) || cmbLogin.SelectedValue == null)
            {
                MessageBox.Show("Заполните фамилию, имя и выберите логин");
                return;
            }

            string selectedLogin = cmbLogin.SelectedValue.ToString();

            try
            {
                using (SqlConnection conn = new SqlConnection(_connStr))
                {
                    conn.Open();

                    string checkQuery = "SELECT COUNT(*) FROM client WHERE login_name = @log";
                    if (_clientId.HasValue)
                        checkQuery += " AND ID_client != @id";

                    SqlCommand checkCmd = new SqlCommand(checkQuery, conn);
                    checkCmd.Parameters.AddWithValue("@log", selectedLogin);
                    if (_clientId.HasValue)
                        checkCmd.Parameters.AddWithValue("@id", _clientId.Value);

                    int existingCount = (int)checkCmd.ExecuteScalar();

                    if (existingCount > 0)
                    {
                        MessageBox.Show($"Клиент с логином '{selectedLogin}' уже существует.");
                        return;
                    }

                    SqlCommand cmd;
                    if (_clientId.HasValue)
                    {
                        cmd = new SqlCommand("UPDATE client " +
                            "SET lastname_client=@ln, name_client=@fn, middlename_client=@mn, login_name=@log " +
                            "WHERE ID_client=@id", conn);
                        cmd.Parameters.AddWithValue("@id", _clientId);
                    }
                    else
                    {
                        cmd = new SqlCommand("INSERT INTO client (" +
                            "lastname_client, name_client, middlename_client, login_name) " +
                            "VALUES (@ln, @fn, @mn, @log)", conn);
                    }

                    cmd.Parameters.AddWithValue("@ln", txtLastName.Text.Trim());
                    cmd.Parameters.AddWithValue("@fn", txtFirstName.Text.Trim());
                    cmd.Parameters.AddWithValue("@mn", string.IsNullOrWhiteSpace(txtMiddleName.Text) ? 
                        DBNull.Value : txtMiddleName.Text.Trim());
                    cmd.Parameters.AddWithValue("@log", selectedLogin);
                    cmd.ExecuteNonQuery();
                }
                DialogResult = true;
            }
            catch (Exception ex) { MessageBox.Show("Ошибка: " + ex.Message); }
        }

        private void BtnPromote_Click(object sender, RoutedEventArgs e)
        {
            if (_clientId == null || cmbLogin.SelectedValue == null) return;

            int ticketCount = 0;
            using (SqlConnection conn = new SqlConnection(_connStr))
            {
                conn.Open();
                SqlCommand cmd = new SqlCommand("SELECT COUNT(*) " +
                    "FROM ticket " +
                    "WHERE ID_client=@id", conn);
                cmd.Parameters.AddWithValue("@id", _clientId);
                ticketCount = (int)cmd.ExecuteScalar();
            }

            if (ticketCount > 0)
            {
                MessageBoxResult warnResult = MessageBox.Show(
                    $"У клиента есть {ticketCount} билет(ов). " +
                    $"При повышении до кассира история продаж будет очищена " +
                    $"(ID клиента в билетах станет NULL). Продолжить?",
                    "Предупреждение", MessageBoxButton.YesNo, MessageBoxImage.Warning);

                if (warnResult == MessageBoxResult.No) return;
            }

            if (MessageBox.Show("Сделать клиента кассиром? " +
                "Запись клиента будет удалена.",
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
                            "SET ID_client=NULL " +
                            "WHERE ID_client=@id", conn, trans)
                        { Parameters = { new SqlParameter("@id", _clientId) } }.ExecuteNonQuery();

                        new SqlCommand("UPDATE logins " +
                            "SET role='кассир' " +
                            "WHERE login_name=@log", conn, trans)
                        { Parameters = { new SqlParameter("@log", 
                        cmbLogin.SelectedValue.ToString()) } }.ExecuteNonQuery();

                        new SqlCommand("INSERT INTO cashier (lastname_cashier, " +
                                "name_cashier, " +
                                "middlename_cashier, " +
                                "date_of_employment_cashier, " +
                                "login_name) " +
                            "SELECT lastname_client, " +
                                "name_client, " +
                                "middlename_client, " +
                                "GETDATE(), " +
                                "login_name " +
                            "FROM client " +
                            "WHERE ID_client=@id", conn, trans)
                        { Parameters = { new SqlParameter("@id", _clientId) } }.ExecuteNonQuery();

                        new SqlCommand("DELETE FROM client " +
                            "WHERE ID_client=@id", conn, trans)
                        { Parameters = { new SqlParameter("@id", _clientId) } }.ExecuteNonQuery();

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
            if (_clientId == null) return;
            if (MessageBox.Show("Удалить клиента?", "Подтверждение", 
                MessageBoxButton.YesNo) == MessageBoxResult.No) return;

            try
            {
                using (SqlConnection conn = new SqlConnection(_connStr))
                {
                    conn.Open();
                    SqlCommand cmd = new SqlCommand("DELETE FROM client " +
                        "WHERE ID_client=@id", conn);
                    cmd.Parameters.AddWithValue("@id", _clientId);
                    cmd.ExecuteNonQuery();
                }
                DialogResult = true;
            }
            catch (Exception ex) { MessageBox.Show("Ошибка: " + ex.Message); }
        }
    }
}