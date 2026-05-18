using System;
using System.Data;
using System.Windows;
using System.Windows.Controls;
using Microsoft.Data.SqlClient;

namespace FilmStudioPracticApp.Views
{
    public partial class SessionEditWindow : Window
    {
        private readonly int? _sessionId;
        private readonly string _connStr = DataAccess.DatabaseContext.ConnectionString;

        public SessionEditWindow(int? sessionId = null)
        {
            InitializeComponent();
            _sessionId = sessionId;

            var txtFilm = cmbFilm.Template.FindName("PART_EditableTextBox", cmbFilm) as TextBox;
            if (txtFilm != null)
                txtFilm.TextChanged += (s, e) => FilterCombo(cmbFilm, "film", "name_film", "ID_film");

            var txtHall = cmbHall.Template.FindName("PART_EditableTextBox", cmbHall) as TextBox;
            if (txtHall != null)
                txtHall.TextChanged += (s, e) => FilterCombo(cmbHall, "film_hall",
                    "CAST(ID_film_hall AS NVARCHAR) + ' (' + CAST(seats_in_film_hall AS NVARCHAR) + ')'",
                    "ID_film_hall");
            if (_sessionId.HasValue)
                LoadSession();
            else
            {
                LoadFullList(cmbFilm, "film", "name_film", "ID_film");
                LoadFullList(cmbHall, "film_hall",
                    "CAST(ID_film_hall AS NVARCHAR) + ' (' + CAST(seats_in_film_hall AS NVARCHAR) + ')'",
                    "ID_film_hall");
                BtnDelete.Visibility = Visibility.Collapsed;
            }
        }

        private void LoadSession()
        {
            using (SqlConnection conn = new SqlConnection(_connStr))
            {
                conn.Open();
                string q = "SELECT ID_film, ID_film_hall, start_session, end_session, price_ticket " +
                           "FROM session_schedule WHERE ID_session_schedule = @id"; SqlCommand cmd = new SqlCommand(q, conn);
                cmd.Parameters.AddWithValue("@id", _sessionId);
                using (var reader = cmd.ExecuteReader())
                {
                    if (reader.Read())
                    {
                        int filmId = reader.GetInt32(0);
                        int hallId = reader.GetInt32(1);
                        DateTime start = reader.GetDateTime(2);
                        DateTime end = reader.GetDateTime(3);
                        double price = reader.GetDouble(4);
                        reader.Close();

                        LoadFullList(cmbFilm, "film", "name_film", "ID_film");
                        cmbFilm.SelectedValue = filmId;

                        LoadFullList(cmbHall, "film_hall", 
                            "CAST(ID_film_hall AS NVARCHAR) + " +
                            "' (' + CAST(seats_in_film_hall AS NVARCHAR) + ')'", "ID_film_hall");
                        cmbHall.SelectedValue = hallId;

                        dpDate.SelectedDate = start.Date;
                        txtStartTime.Text = start.ToString("HH:mm");
                        txtEndTime.Text = end.ToString("HH:mm");
                        txtPrice.Text = price.ToString("F2");
                    }
                }
            }
        }

        private void LoadFullList(ComboBox combo, string table, string displayCol, string idCol)
        {
            using (SqlConnection conn = new SqlConnection(_connStr))
            {
                conn.Open();
                string q = $"SELECT {idCol}, {displayCol} AS Display FROM {table}";
                SqlDataAdapter da = new SqlDataAdapter(q, conn);
                DataTable dt = new DataTable();
                da.Fill(dt);
                combo.ItemsSource = dt.DefaultView;
                combo.SelectedValuePath = idCol;
                combo.DisplayMemberPath = "Display";
            }
        }

        private void FilterCombo(ComboBox combo, string table, string displayCol, string idCol)
        {
            string f = combo.Text ?? "";
            object sel = combo.SelectedValue;
            using (SqlConnection conn = new SqlConnection(_connStr))
            {
                conn.Open();
                string q = $"SELECT {idCol}, {displayCol} AS Display FROM {table}";
                if (!string.IsNullOrWhiteSpace(f))
                    q += $" WHERE {displayCol} LIKE '%'+@f+'%'";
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

        private void BtnSave_Click(object sender, RoutedEventArgs e)
        {
            if (cmbFilm.SelectedValue == null || cmbHall.SelectedValue == null ||
                dpDate.SelectedDate == null || string.IsNullOrWhiteSpace(txtStartTime.Text) ||
                string.IsNullOrWhiteSpace(txtEndTime.Text) || !double.TryParse(txtPrice.Text, out double price))
            {
                MessageBox.Show("Заполните все поля корректно");
                return;
            }
            DateTime start = dpDate.SelectedDate.Value + TimeSpan.Parse(txtStartTime.Text);
            DateTime end = dpDate.SelectedDate.Value + TimeSpan.Parse(txtEndTime.Text);
            if (end <= start) { MessageBox.Show("Время окончания должно быть позже начала"); return; }

            using (SqlConnection conn = new SqlConnection(_connStr))
            {
                conn.Open();
                SqlCommand cmd;
                if (_sessionId.HasValue)
                {
                    cmd = new SqlCommand("UPDATE session_schedule SET " +
                        "ID_film=@fid, ID_film_hall=@hid, start_session=@st, end_session=@en, price_ticket=@pr " +
                        "WHERE ID_session_schedule=@id", conn);
                    cmd.Parameters.AddWithValue("@id", _sessionId);
                }
                else
                    cmd = new SqlCommand("INSERT INTO session_schedule (" +
                        "ID_film, ID_film_hall, start_session, end_session, price_ticket) " +
                        "VALUES (@fid, @hid, @st, @en, @pr)", conn);
                cmd.Parameters.AddWithValue("@fid", (int)cmbFilm.SelectedValue);
                cmd.Parameters.AddWithValue("@hid", (int)cmbHall.SelectedValue);
                cmd.Parameters.AddWithValue("@st", start);
                cmd.Parameters.AddWithValue("@en", end);
                cmd.Parameters.AddWithValue("@pr", price);
                cmd.ExecuteNonQuery();
            }
            DialogResult = true;
        }

        private void BtnDelete_Click(object sender, RoutedEventArgs e)
        {
            if (!_sessionId.HasValue) return;
            if (MessageBox.Show("Удалить сеанс?", "Подтверждение", 
                MessageBoxButton.YesNo) == MessageBoxResult.No) return;

            try
            {
                using (SqlConnection conn = new SqlConnection(_connStr))
                {
                    conn.Open();
                    SqlCommand cmd = new SqlCommand("DELETE FROM session_schedule " +
                                                    "WHERE ID_session_schedule=@id", conn);
                    cmd.Parameters.AddWithValue("@id", _sessionId);
                    cmd.ExecuteNonQuery();
                }
                DialogResult = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show("Ошибка удаления: " + ex.Message);
            }
        }
    }
}