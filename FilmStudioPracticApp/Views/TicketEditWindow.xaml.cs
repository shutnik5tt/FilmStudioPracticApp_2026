using System;
using System.Data;
using System.Windows;
using Microsoft.Data.SqlClient;

namespace FilmStudioPracticApp.Views
{
    public partial class TicketEditWindow : Window
    {
        private readonly int? _ticketId;
        private int? _preselectedSessionId;
        private readonly string _connStr = DataAccess.DatabaseContext.ConnectionString;

        public TicketEditWindow(int? ticketId = null, int? sessionId = null)
        {
            InitializeComponent();
            _ticketId = ticketId;
            _preselectedSessionId = sessionId;

            var txtClient = cmbClient.Template.FindName("PART_EditableTextBox", cmbClient) as 
                System.Windows.Controls.TextBox;
            if (txtClient != null) txtClient.TextChanged += (s, e) => FilterClientCombo();

            var txtSession = cmbSession.Template.FindName("PART_EditableTextBox", cmbSession) as 
                System.Windows.Controls.TextBox;
            if (txtSession != null) txtSession.TextChanged += (s, e) => FilterSessionCombo();

            var txtCashier = cmbCashier.Template.FindName("PART_EditableTextBox", cmbCashier) as 
                System.Windows.Controls.TextBox;
            if (txtCashier != null) txtCashier.TextChanged += (s, e) => FilterCashierCombo();

            if (_ticketId.HasValue)
            {
                LoadTicket();
            }
            else
            {
                LoadFullClientList();
                LoadFullSessionList();
                LoadFullCashierList();

                if (_preselectedSessionId.HasValue)
                {
                    cmbSession.SelectedValue = _preselectedSessionId.Value;
                    cmbSession.IsEnabled = false;
                }

                var btnDelete = FindName("BtnDelete") as System.Windows.Controls.Button;
                if (btnDelete != null)
                    btnDelete.Visibility = Visibility.Collapsed;
            }
        }

        private void LoadTicket()
        {
            using (SqlConnection conn = new SqlConnection(_connStr))
            {
                conn.Open();
                string q = "SELECT ID_client, ID_session_schedule, ID_cashier " +
                    "FROM ticket WHERE ID_ticket=@id";
                SqlCommand cmd = new SqlCommand(q, conn);
                cmd.Parameters.AddWithValue("@id", _ticketId);
                using (var reader = cmd.ExecuteReader())
                {
                    if (reader.Read())
                    {
                        object clientId = reader.IsDBNull(0) ? null : (object)reader.GetInt32(0);
                        int sessionId = reader.GetInt32(1);
                        object cashierId = reader.IsDBNull(2) ? null : (object)reader.GetInt32(2);
                        reader.Close();

                        LoadFullClientList();
                        if (clientId != null) cmbClient.SelectedValue = clientId;

                        LoadFullSessionList();
                        cmbSession.SelectedValue = sessionId;

                        LoadFullCashierList();
                        if (cashierId != null) cmbCashier.SelectedValue = cashierId;
                    }
                }
            }
        }

        private void LoadFullClientList()
        {
            using (SqlConnection conn = new SqlConnection(_connStr))
            {
                conn.Open();
                SqlDataAdapter da = new SqlDataAdapter("SELECT " +
                    "ID_client, lastname_client + ' ' + name_client AS Display " +
                    "FROM client", conn);
                DataTable dt = new DataTable();
                da.Fill(dt);
                cmbClient.ItemsSource = dt.DefaultView;
                cmbClient.SelectedValuePath = "ID_client";
                cmbClient.DisplayMemberPath = "Display";
            }
        }

        private void LoadFullSessionList()
        {
            using (SqlConnection conn = new SqlConnection(_connStr))
            {
                conn.Open();
                SqlDataAdapter da = new SqlDataAdapter(@"SELECT 
                    ss.ID_session_schedule, f.name_film + ' ' + 
                    CONVERT(NVARCHAR, ss.start_session, 120) AS Display 
                    FROM session_schedule ss 
                    JOIN film f ON ss.ID_film = f.ID_film", conn);
                DataTable dt = new DataTable();
                da.Fill(dt);
                cmbSession.ItemsSource = dt.DefaultView;
                cmbSession.SelectedValuePath = "ID_session_schedule";
                cmbSession.DisplayMemberPath = "Display";
            }
        }

        private void LoadFullCashierList()
        {
            using (SqlConnection conn = new SqlConnection(_connStr))
            {
                conn.Open();
                SqlDataAdapter da = new SqlDataAdapter("SELECT ID_cashier, " +
                    "lastname_cashier + ' ' + name_cashier AS Display " +
                    "FROM cashier", conn);
                DataTable dt = new DataTable();
                da.Fill(dt);
                cmbCashier.ItemsSource = dt.DefaultView;
                cmbCashier.SelectedValuePath = "ID_cashier";
                cmbCashier.DisplayMemberPath = "Display";
            }
        }

        private void FilterCombo(System.Windows.Controls.ComboBox combo, 
            string query, string filterCol, string idCol, string displayExpr)
        {
            string f = combo.Text ?? "";
            object sel = combo.SelectedValue;
            using (SqlConnection conn = new SqlConnection(_connStr))
            {
                conn.Open();
                string q = $"SELECT {idCol}, {displayExpr} AS Display FROM ({query}) src";
                if (!string.IsNullOrWhiteSpace(f))
                    q += $" WHERE {filterCol} LIKE '%'+@f+'%'";
                SqlDataAdapter da = new SqlDataAdapter(q, conn);
                if (!string.IsNullOrWhiteSpace(f))
                    da.SelectCommand.Parameters.AddWithValue("@f", f);
                DataTable dt = new DataTable();
                da.Fill(dt);
                combo.ItemsSource = dt.DefaultView;
                combo.SelectedValuePath = idCol;
                combo.DisplayMemberPath = "Display";
                combo.SelectedValue = sel;
            }
        }

        private void FilterClientCombo() => FilterCombo(cmbClient, "SELECT " +
            "ID_client, lastname_client + ' ' + name_client AS Display, " +
            "lastname_client + ' ' + name_client AS FilterCol " +
            "FROM client", "FilterCol", "ID_client", "Display");
        private void FilterSessionCombo() => FilterCombo(cmbSession, 
            "SELECT ss.ID_session_schedule, f.name_film + ' ' + " +
            "CONVERT(NVARCHAR, ss.start_session, 120) AS Display, f.name_film + ' ' + " +
            "CONVERT(NVARCHAR, ss.start_session, 120) AS FilterCol " +
            "FROM session_schedule ss " +
            "JOIN film f ON ss.ID_film = f.ID_film", 
            "FilterCol", "ID_session_schedule", "Display");
        private void FilterCashierCombo() => FilterCombo(cmbCashier, 
            "SELECT ID_cashier, lastname_cashier + ' ' + name_cashier AS Display, " +
            "lastname_cashier + ' ' + name_cashier AS FilterCol " +
            "FROM cashier", "FilterCol", "ID_cashier", "Display");

        private void BtnSave_Click(object sender, RoutedEventArgs e)
        {
            if (cmbSession.SelectedValue == null)
            {
                MessageBox.Show("Выберите сеанс");
                return;
            }
            if (cmbClient.SelectedValue == null && cmbCashier.SelectedValue == null)
            {
                MessageBox.Show("Заполните хотя бы одного: клиента или кассира");
                return;
            }

            try
            {
                using (SqlConnection conn = new SqlConnection(_connStr))
                {
                    conn.Open();
                    SqlCommand cmd;
                    if (_ticketId.HasValue)
                    {
                        cmd = new SqlCommand("UPDATE ticket SET ID_cashier=@cash, " +
                            "ID_session_schedule=@sess, ID_client=@cli WHERE ID_ticket=@id", conn);
                        cmd.Parameters.AddWithValue("@id", _ticketId);
                    }
                    else
                    {
                        cmd = new SqlCommand("INSERT INTO ticket " +
                            "(ID_cashier, ID_session_schedule, ID_client) " +
                            "VALUES (@cash, @sess, @cli)", conn);
                    }
                    cmd.Parameters.AddWithValue("@cash", cmbCashier.SelectedValue != null ? 
                        (object)(int)cmbCashier.SelectedValue : DBNull.Value);
                    cmd.Parameters.AddWithValue("@sess", (int)cmbSession.SelectedValue);
                    cmd.Parameters.AddWithValue("@cli", cmbClient.SelectedValue != null ? 
                        (object)(int)cmbClient.SelectedValue : DBNull.Value);
                    cmd.ExecuteNonQuery();
                }
                DialogResult = true;
            }
            catch (Exception ex) { MessageBox.Show("Ошибка: " + ex.Message); }
        }

        private void BtnDelete_Click(object sender, RoutedEventArgs e)
        {
            if (_ticketId == null) return;
            if (MessageBox.Show("Удалить билет?", "Подтверждение", 
                MessageBoxButton.YesNo) == MessageBoxResult.No) return;

            try
            {
                using (SqlConnection conn = new SqlConnection(_connStr))
                {
                    conn.Open();
                    SqlCommand cmd = new SqlCommand("DELETE FROM ticket " +
                        "WHERE ID_ticket=@id", conn);
                    cmd.Parameters.AddWithValue("@id", _ticketId);
                    cmd.ExecuteNonQuery();
                }
                DialogResult = true;
            }
            catch (Exception ex) { MessageBox.Show("Ошибка: " + ex.Message); }
        }
    }
}