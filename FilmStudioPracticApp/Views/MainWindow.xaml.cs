using System;
using System.Collections.Generic;
using System.Data;
using System.Linq;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Data;
using Microsoft.Data.SqlClient;
using Microsoft.Win32;
using ExcelApp = Microsoft.Office.Interop.Excel.Application;
using ExcelWorkbook = Microsoft.Office.Interop.Excel.Workbook;
using ExcelWorksheet = Microsoft.Office.Interop.Excel.Worksheet;

namespace FilmStudioPracticApp.Views
{
    public partial class MainWindow : Window
    {
        private string connectionString = DataAccess.DatabaseContext.ConnectionString;
        private string _userRole;
        private string _userLogin;
        private string _currentTable = "";
        private string _currentQuery = "";
        private DataTable _originalDataTable;
        private string _currentUserType = "";
        private int? _currentPersonId = null;
        private string _currentPersonType = "";
        private string _sessionBaseQuery = "";
        private DataTable _sessionOriginalDataTable;

        public MainWindow(string role, string login)
        {
            InitializeComponent();
            _userRole = role.ToLower().Trim();
            _userLogin = login;
            txtUserStatus.Text = $"Логин: {login}\nРоль: {role}";

            if (_userRole == "клиент")
            {
                using (var conn = new SqlConnection(connectionString))
                {
                    conn.Open();
                    var cmd = new SqlCommand("SELECT ID_client " +
                        "FROM client " +
                        "WHERE login_name=@log", conn);
                    cmd.Parameters.AddWithValue("@log", _userLogin);
                    _currentPersonId = cmd.ExecuteScalar() as int?;
                    _currentPersonType = "client";
                }
            }
            else if (_userRole == "кассир")
            {
                using (var conn = new SqlConnection(connectionString))
                {
                    conn.Open();
                    var cmd = new SqlCommand("SELECT ID_cashier " +
                        "FROM cashier " +
                        "WHERE login_name=@log", conn);
                    cmd.Parameters.AddWithValue("@log", _userLogin);
                    _currentPersonId = cmd.ExecuteScalar() as int?;
                    _currentPersonType = "cashier";
                }
            }

            ConfigureAccess();

            dpDateFrom.SelectedDateChanged += (s, e) => ApplySessionFilters(s, e);
            dpDateTo.SelectedDateChanged += (s, e) => ApplySessionFilters(s, e);
            txtTimeFrom.TextChanged += (s, e) => ApplySessionFilters(s, e);
            txtTimeTo.TextChanged += (s, e) => ApplySessionFilters(s, e);
            chkOnlyActive.Checked += (s, e) => ApplySessionFilters(s, e);
            chkOnlyActive.Unchecked += (s, e) => ApplySessionFilters(s, e);
        }

        private void ConfigureAccess()
        {
            if (_userRole == "клиент")
            {
                btnLogins.Visibility = Visibility.Collapsed;
                btnActors.Visibility = Visibility.Collapsed;
                btnDirectors.Visibility = Visibility.Collapsed;
                btnHalls.Visibility = Visibility.Collapsed;
                btnAdd.Visibility = Visibility.Collapsed;
            }
            else if (_userRole == "кассир")
            {
                btnLogins.Visibility = Visibility.Collapsed;
                btnActors.Visibility = Visibility.Collapsed;
                btnDirectors.Visibility = Visibility.Collapsed;
                btnFilms.Visibility = Visibility.Collapsed;
                btnHalls.Visibility = Visibility.Collapsed;
            }
            else
            {
                btnUsers.Visibility = Visibility.Visible;
                btnLogins.Visibility = Visibility.Collapsed;
            }
        }

        private void LoadData(string query, string title)
        {
            txtTableName.Text = title;
            try
            {
                using (SqlConnection conn = new SqlConnection(connectionString))
                {
                    SqlDataAdapter adapter = new SqlDataAdapter(query, conn);
                    _originalDataTable = new DataTable();
                    adapter.Fill(_originalDataTable);
                    dgMain.ItemsSource = _originalDataTable.DefaultView;
                    txtSearch.Text = "";
                }
            }
            catch (Exception ex) { MessageBox.Show("Ошибка загрузки: " + ex.Message); }
        }

        private void PopulateSearchColumns()
        {
            cmbSearchColumn.Items.Clear();
            cmbSearchColumn.Tag = null;

            var map = new Dictionary<string, string>();

            foreach (var col in dgMain.Columns)
            {
                if (col is DataGridTextColumn textCol
                    && textCol.Visibility == Visibility.Visible
                    && textCol.Binding is System.Windows.Data.Binding binding
                    && !string.IsNullOrEmpty(binding.Path?.Path)
                    && textCol.Header is string header
                    && !string.IsNullOrEmpty(header))
                {
                    map[header] = binding.Path.Path;
                    cmbSearchColumn.Items.Add(header);
                }
            }

            cmbSearchColumn.Tag = map;
            if (cmbSearchColumn.Items.Count > 0)
                cmbSearchColumn.SelectedIndex = 0;
        }

        private void TxtSearch_TextChanged(object sender, 
            TextChangedEventArgs e) => ApplyFilter();
        private void CmbSearchColumn_SelectionChanged(object sender, 
            SelectionChangedEventArgs e) => ApplyFilter();

        private void ApplyFilter()
        {
            if (_originalDataTable == null) return;
            DataView dv = (DataView)dgMain.ItemsSource;
            string header = cmbSearchColumn.SelectedItem as string;
            string text = txtSearch.Text.Trim();

            if (string.IsNullOrEmpty(header) || string.IsNullOrEmpty(text))
            {
                dv.RowFilter = "";
                return;
            }

            string bindingPath = header;
            if (cmbSearchColumn.Tag is Dictionary<string, string> map && 
                map.TryGetValue(header, out string path))
                bindingPath = path;

            string escaped = text.Replace("'", "''");
            dv.RowFilter = $"CONVERT([{bindingPath}], 'System.String') LIKE '%{escaped}%'";
        }

        private void UpdateCrudVisibility()
        {
            bool canEdit = _userRole == "администратор" ||
                           (_userRole == "кассир" && _currentTable == "tickets");
            if (_currentTable == "users")
            {
                cmbUserType.Visibility = Visibility.Visible;
                btnAdd.Visibility = Visibility.Visible;
            }
            else
            {
                cmbUserType.Visibility = Visibility.Collapsed;
                btnAdd.Visibility = canEdit ? Visibility.Visible : Visibility.Collapsed;
            }
            if (_userRole == "кассир" && _currentTable == "tickets")
            {
                btnAdd.Visibility = Visibility.Collapsed;
            }
        }

        private void SetTable(string table, string query, string title)
        {
            _currentTable = table;
            _currentQuery = query;

            if (table == "sessions")
            {
                _sessionBaseQuery = query;
                LoadSessionDataWithFilters();
                spSearch.Visibility = Visibility.Collapsed;
            }
            else
            {
                LoadData(query, title);
                spSearch.Visibility = Visibility.Visible;
            }

            ConfigureColumns(table);
            UpdateCrudVisibility();

            spSessionFilters.Visibility = (table == "sessions") ? 
                Visibility.Visible : Visibility.Collapsed;
            txtTableName.Visibility = (table == "sessions") ? 
                Visibility.Collapsed : Visibility.Visible;

            if (table != "sessions")
                PopulateSearchColumns();
        }

        private void LoadSessionDataWithFilters()
        {
            try
            {
                var conditions = new List<string>();
                var parameters = new List<SqlParameter>();

                if (!string.IsNullOrWhiteSpace(txtFilmNameFilter.Text))
                {
                    conditions.Add("f.name_film LIKE @filmName");
                    parameters.Add(new SqlParameter("@filmName", $"%{txtFilmNameFilter.Text.Trim()}%"));
                }

                if (dpDateFrom.SelectedDate.HasValue)
                {
                    var date = dpDateFrom.SelectedDate.Value.Date;
                    if (TryParseTime(txtTimeFrom.Text, out TimeSpan timeFrom))
                        date = date + timeFrom;
                    conditions.Add("ss.start_session >= @dateFrom");
                    parameters.Add(new SqlParameter("@dateFrom", date) 
                    { SqlDbType = System.Data.SqlDbType.DateTime });
                }

                if (dpDateTo.SelectedDate.HasValue)
                {
                    var date = dpDateTo.SelectedDate.Value.Date;
                    if (TryParseTime(txtTimeTo.Text, out TimeSpan timeTo))
                        date = date + timeTo;
                    else
                        date = date.AddDays(1).AddSeconds(-1);
                    conditions.Add("ss.start_session <= @dateTo");
                    parameters.Add(new SqlParameter("@dateTo", date) 
                    { SqlDbType = System.Data.SqlDbType.DateTime });
                }

                if (chkOnlyActive.IsChecked == true)
                    conditions.Add("ss.start_session > GETDATE()");

                string query = conditions.Count > 0
                    ? _sessionBaseQuery + " WHERE " + string.Join(" AND ", conditions)
                    : _sessionBaseQuery;

                using (SqlConnection conn = new SqlConnection(connectionString))
                {
                    SqlCommand cmd = new SqlCommand(query, conn);
                    cmd.Parameters.AddRange(parameters.ToArray());
                    SqlDataAdapter adapter = new SqlDataAdapter(cmd);
                    DataTable dt = new DataTable();
                    adapter.Fill(dt);
                    dgMain.ItemsSource = dt.DefaultView;
                    _originalDataTable = dt;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Ошибка загрузки сеансов: " + ex.Message);
            }
        }

        private bool TryParseTime(string text, out TimeSpan result)
        {
            result = TimeSpan.Zero;
            if (string.IsNullOrWhiteSpace(text)) return false;

            text = text.Trim();
            if (text.Length == 4 && !text.Contains(':'))
                text = text.Substring(0, 2) + ":" + text.Substring(2, 2);
            return TimeSpan.TryParseExact(text, new[] { @"h\:mm", @"hh\:mm" }, 
                null, out result);
        }

        private void ApplySessionFilters(object sender, RoutedEventArgs e)
        {
            if (_currentTable == "sessions")
                LoadSessionDataWithFilters();
        }

        private void BtnClearSessionFilters_Click(object sender, RoutedEventArgs e)
        {
            txtFilmNameFilter.Text = "";
            dpDateFrom.SelectedDate = null;
            dpDateTo.SelectedDate = null;
            txtTimeFrom.Text = "";
            txtTimeTo.Text = "";
            chkOnlyActive.IsChecked = false;
            LoadSessionDataWithFilters();
        }

        private void ConfigureColumns(string table)
        {
            dgMain.Columns.Clear();
            bool canEdit = _userRole == "администратор" || 
                (_userRole == "кассир" && table == "tickets");

            switch (table)
            {
                case "films":
                    dgMain.Columns.Add(CreateColumn("ID", "ID", true));
                    dgMain.Columns.Add(CreateColumn("Название", "Название", false,
                        new DataGridLength(2, DataGridLengthUnitType.Star)));
                    dgMain.Columns.Add(CreateColumn("Год", "Год", false, 60));
                    dgMain.Columns.Add(CreateColumn("Описание", "Описание", false, 
                        new DataGridLength(3, DataGridLengthUnitType.Star)));
                    dgMain.Columns.Add(CreateButtonColumn("", "Подробнее", "BtnDetails_Click", 120));
                    if (canEdit)
                        dgMain.Columns.Add(CreateButtonColumn("", "Изменить", "BtnEditRow_Click", 120));
                    break;

                case "sessions":
                    dgMain.Columns.Add(CreateColumn("ID", "ID", true));
                    dgMain.Columns.Add(CreateColumn("Фильм", "Фильм", false, 
                        new DataGridLength(2, DataGridLengthUnitType.Star)));
                    dgMain.Columns.Add(CreateColumn("Зал", "Зал", false, 40));
                    dgMain.Columns.Add(CreateColumn("Мест", "Мест", false, 65));
                    dgMain.Columns.Add(CreateColumn("Занято", "Занято", false, 80));
                    dgMain.Columns.Add(CreateColumn("Начало", "Начало", false, 155, null));
                    dgMain.Columns.Add(CreateColumn("Конец", "Конец", false, 155, null));
                    dgMain.Columns.Add(CreateColumn("Цена", "Цена", false, 60, "F2"));
                    dgMain.Columns.Add(CreateStatusColumn("Статус", "Статус"));
                    if (_userRole != "клиент")
                        dgMain.Columns.Add(CreateButtonColumn("", "Подробнее", "BtnDetails_Click", 95));

                    if (_userRole != "администратор")
                        dgMain.Columns.Add(CreateDynamicBuyButtonColumn());
                    break;

                case "halls":
                    dgMain.Columns.Add(CreateColumn("Номер", "ID", false, 80));
                    dgMain.Columns.Add(CreateColumn("Количество мест", "Количество_мест", 
                        false, new DataGridLength(1, DataGridLengthUnitType.Star)));
                    if (canEdit)
                        dgMain.Columns.Add(CreateButtonColumn("", "Изменить", "BtnEditRow_Click", 110));
                    break;

                case "actors":
                    dgMain.Columns.Add(CreateColumn("ID", "ID", true));
                    dgMain.Columns.Add(CreateColumn("Фамилия", "Фамилия",
                        false, new DataGridLength(1, DataGridLengthUnitType.Star)));
                    dgMain.Columns.Add(CreateColumn("Имя", "Имя", false, 
                        new DataGridLength(1, DataGridLengthUnitType.Star)));
                    dgMain.Columns.Add(CreateColumn("Отчество", "Отчество", false,
                        new DataGridLength(1, DataGridLengthUnitType.Star)));
                    dgMain.Columns.Add(CreateColumn("Дата рождения", "Дата рождения", 
                        false, 130, "dd.MM.yyyy"));
                    if (canEdit)
                        dgMain.Columns.Add(CreateButtonColumn("", "Изменить", "BtnEditRow_Click", 110));
                    break;

                case "directors":
                    dgMain.Columns.Add(CreateColumn("ID", "ID", true));
                    dgMain.Columns.Add(CreateColumn("Фамилия", "Фамилия", false,
                        new DataGridLength(1, DataGridLengthUnitType.Star)));
                    dgMain.Columns.Add(CreateColumn("Имя", "Имя", false, 
                        new DataGridLength(1, DataGridLengthUnitType.Star)));
                    dgMain.Columns.Add(CreateColumn("Отчество", "Отчество", false,
                        new DataGridLength(1, DataGridLengthUnitType.Star)));
                    dgMain.Columns.Add(CreateColumn("Дата рождения", "Дата рождения", 
                        false, 130, "dd.MM.yyyy"));
                    if (canEdit)
                        dgMain.Columns.Add(CreateButtonColumn("", "Изменить", "BtnEditRow_Click", 110));
                    break;

                case "clients":
                    dgMain.Columns.Add(CreateColumn("ID", "ID", true));
                    dgMain.Columns.Add(CreateColumn("Фамилия", "Фамилия", false,
                        new DataGridLength(1, DataGridLengthUnitType.Star)));
                    dgMain.Columns.Add(CreateColumn("Имя", "Имя", false,
                        new DataGridLength(1, DataGridLengthUnitType.Star)));
                    dgMain.Columns.Add(CreateColumn("Отчество", "Отчество", false,
                        new DataGridLength(1, DataGridLengthUnitType.Star)));
                    dgMain.Columns.Add(CreateColumn("Логин", "Логин", false, 110));
                    if (canEdit)
                        dgMain.Columns.Add(CreateButtonColumn("", "Изменить", "BtnEditRow_Click", 110));
                    break;

                case "cashiers":
                    dgMain.Columns.Add(CreateColumn("ID", "ID", true));
                    dgMain.Columns.Add(CreateColumn("Фамилия", "Фамилия", false,
                        new DataGridLength(1, DataGridLengthUnitType.Star)));
                    dgMain.Columns.Add(CreateColumn("Имя", "Имя", false,
                        new DataGridLength(1, DataGridLengthUnitType.Star)));
                    dgMain.Columns.Add(CreateColumn("Отчество", "Отчество", false,
                        new DataGridLength(1, DataGridLengthUnitType.Star)));
                    dgMain.Columns.Add(CreateColumn("Дата приема", "Дата приема",
                        false, 130, "dd.MM.yyyy"));
                    dgMain.Columns.Add(CreateColumn("Логин", "Логин", false, 110));
                    if (canEdit)
                        dgMain.Columns.Add(CreateButtonColumn("", "Изменить", "BtnEditRow_Click", 110));
                    break;

                case "tickets":
                    dgMain.Columns.Add(CreateColumn("ID", "ID", true));
                    dgMain.Columns.Add(CreateColumn("N билета", "ID", false, 80));
                    dgMain.Columns.Add(CreateColumn("Фильм", "Фильм", false,
                        new DataGridLength(1.5, DataGridLengthUnitType.Star)));
                    dgMain.Columns.Add(CreateColumn("Дата показа", "Дата сеанса", false, 155, null));
                    dgMain.Columns.Add(CreateColumn("Номер зала", "Номер зала", false, 100));
                    dgMain.Columns.Add(CreateColumn("Длительность", "Длительность", false, 125));
                    dgMain.Columns.Add(CreateColumn("Цена", "Цена", false, 70, "F2"));
                    dgMain.Columns.Add(CreateButtonColumn("", "Подробнее", "BtnDetails_Click", 110));
                    break;

                case "logins":
                    dgMain.Columns.Add(CreateColumn("ID", "ID", true));
                    dgMain.Columns.Add(CreateColumn("Логин", "Логин", false,
                        new DataGridLength(1, DataGridLengthUnitType.Star)));
                    dgMain.Columns.Add(CreateColumn("Роль", "Роль", false, 125));
                    if (canEdit)
                        dgMain.Columns.Add(CreateButtonColumn("", "Изменить", "BtnEditRow_Click", 110));
                    break;

                case "users":
                    switch (_currentUserType)
                    {
                        case "clients":
                            dgMain.Columns.Add(CreateColumn("ID", "ID", true));
                            dgMain.Columns.Add(CreateColumn("Фамилия", "Фамилия",
                                false, new DataGridLength(1, DataGridLengthUnitType.Star)));
                            dgMain.Columns.Add(CreateColumn("Имя", "Имя", false,
                                new DataGridLength(1, DataGridLengthUnitType.Star)));
                            dgMain.Columns.Add(CreateColumn("Отчество", "Отчество",
                                false, new DataGridLength(1, DataGridLengthUnitType.Star)));
                            dgMain.Columns.Add(CreateColumn("Логин", "Логин", false, 110));
                            dgMain.Columns.Add(CreateButtonColumn("", "Изменить", "BtnEditRow_Click", 110));
                            break;
                        case "cashiers":
                            dgMain.Columns.Add(CreateColumn("ID", "ID", true));
                            dgMain.Columns.Add(CreateColumn("Фамилия", "Фамилия",
                                false, new DataGridLength(1, DataGridLengthUnitType.Star)));
                            dgMain.Columns.Add(CreateColumn("Имя", "Имя", false,
                                new DataGridLength(1, DataGridLengthUnitType.Star)));
                            dgMain.Columns.Add(CreateColumn("Отчество", "Отчество",
                                false, new DataGridLength(1, DataGridLengthUnitType.Star)));
                            dgMain.Columns.Add(CreateColumn("Дата приема", "Дата приема",
                                false, 130, "dd.MM.yyyy"));
                            dgMain.Columns.Add(CreateColumn("Логин", "Логин", false, 110));
                            dgMain.Columns.Add(CreateButtonColumn("", "Изменить", "BtnEditRow_Click", 110));
                            break;
                        case "logins":
                            dgMain.Columns.Add(CreateColumn("ID", "ID", true));
                            dgMain.Columns.Add(CreateColumn("Логин", "Логин", false,
                                new DataGridLength(1, DataGridLengthUnitType.Star)));
                            dgMain.Columns.Add(CreateColumn("Роль", "Роль", false, 125));
                            dgMain.Columns.Add(CreateButtonColumn("", "Изменить", "BtnEditRow_Click", 110));
                            break;
                    }
                    break;
            }
        }

        private DataGridTextColumn CreateColumn(string header,
            string binding, bool hidden, DataGridLength? width = null,
            string stringFormat = null)
        {
            var col = new DataGridTextColumn
            {
                Header = header,
                Binding = stringFormat != null ? new Binding(binding) 
                { StringFormat = stringFormat } : new Binding(binding)
            };
            if (hidden)
                col.Visibility = Visibility.Collapsed;
            else if (width.HasValue)
                col.Width = width.Value;
            return col;
        }

        private DataGridTemplateColumn CreateButtonColumn(string header,
            string buttonText, string clickHandler, double columnWidth)
        {
            var col = new DataGridTemplateColumn { Header = header, Width = columnWidth };
            var factory = new FrameworkElementFactory(typeof(Button));
            factory.SetValue(Button.ContentProperty, buttonText);
            factory.SetValue(Button.TagProperty, new Binding("ID"));
            factory.SetValue(Button.WidthProperty, columnWidth - 14);
            factory.SetValue(Button.HeightProperty, 26.0);
            factory.SetValue(Button.FontSizeProperty, 12.0);
            factory.SetValue(Button.MarginProperty, new Thickness(2, 0, 2, 0));
            factory.SetValue(Button.PaddingProperty, new Thickness(4, 0, 4, 0));
            factory.AddHandler(Button.ClickEvent, new RoutedEventHandler((s, e) =>
            {
                Button btn = s as Button;
                if (btn?.Tag == null) return;
                int id = Convert.ToInt32(btn.Tag);
                if (clickHandler == "BtnDetails_Click")
                    ShowDetails(id);
                else if (clickHandler == "BtnEditRow_Click")
                    EditRow(id);
                else if (clickHandler == "BuyTicket_Click")
                    BuyTicketForSession(id);
            }));
            var template = new DataTemplate();
            template.VisualTree = factory;
            col.CellTemplate = template;
            return col;
        }

        private DataGridTemplateColumn CreateStatusColumn(string header, string binding)
        {
            var col = new DataGridTemplateColumn { Header = header, Width = 80 };
            var factory = new FrameworkElementFactory(typeof(TextBlock));
            factory.SetBinding(TextBlock.TextProperty, new Binding(binding));
            factory.SetValue(TextBlock.HorizontalAlignmentProperty, HorizontalAlignment.Center);
            factory.SetValue(TextBlock.VerticalAlignmentProperty, VerticalAlignment.Center);
            factory.SetValue(TextBlock.FontSizeProperty, 12.0);
            factory.SetValue(TextBlock.FontWeightProperty, FontWeights.Bold);
            var template = new DataTemplate();
            template.VisualTree = factory;
            col.CellTemplate = template;
            return col;
        }

        private void ShowDetails(int id)
        {
            switch (_currentTable)
            {
                case "films":
                    ShowFilmDetails(id);
                    break;
                case "sessions":
                    int filmId = GetFilmIdBySession(id);
                    if (filmId > 0) ShowFilmDetails(filmId);
                    break;
                case "tickets":
                    var ticketDetailsWindow = new TicketDetailsWindow(id);
                    ticketDetailsWindow.Owner = this;
                    ticketDetailsWindow.ShowDialog();
                    break;
            }
        }

        private int GetFilmIdBySession(int sessionId)
        {
            using (SqlConnection conn = new SqlConnection(connectionString))
            {
                conn.Open();
                SqlCommand cmd = new SqlCommand("SELECT ID_film FROM session_schedule" +
                    "WHERE ID_session_schedule=@id", conn);
                cmd.Parameters.AddWithValue("@id", sessionId);
                object result = cmd.ExecuteScalar();
                return result != null ? Convert.ToInt32(result) : 0;
            }
        }

        private void ShowFilmDetails(int filmId)
        {
            string actors = "";
            string directors = "";
            using (SqlConnection conn = new SqlConnection(connectionString))
            {
                conn.Open();
                SqlCommand cmdA = new SqlCommand(
                    "SELECT a.lastname_actor + ' ' + a.name_actor " +
                    "FROM actor a " +
                    "JOIN actor_film af ON a.ID_actor = af.ID_actor " +
                    "WHERE af.ID_film = @id", conn);
                cmdA.Parameters.AddWithValue("@id", filmId);
                using (var r = cmdA.ExecuteReader())
                {
                    List<string> list = new List<string>();
                    while (r.Read()) list.Add(r.GetString(0));
                    actors = list.Count > 0 ? string.Join(", ", list) : "не указаны";
                }

                SqlCommand cmdD = new SqlCommand(
                    "SELECT d.lastname_director + ' ' + d.name_director " +
                    "FROM director d " +
                    "JOIN director_film df ON d.ID_director = df.ID_director " +
                    "WHERE df.ID_film = @id", conn);
                cmdD.Parameters.AddWithValue("@id", filmId);
                using (var r = cmdD.ExecuteReader())
                {
                    List<string> list = new List<string>();
                    while (r.Read()) list.Add(r.GetString(0));
                    directors = list.Count > 0 ? string.Join(", ", list) : "не указаны";
                }
            }
            MessageBox.Show($"Актёры: {actors}\nРежиссёры: {directors}", "Подробнее о фильме");
        }

        private void ShowTicketDetails(int ticketId)
        {
            string info = "";
            using (SqlConnection conn = new SqlConnection(connectionString))
            {
                conn.Open();
                SqlCommand cmd = new SqlCommand(
                    "SELECT c.lastname_client + ' ' + c.name_client, " +
                    "cs.lastname_cashier + ' ' + cs.name_cashier " +
                    "FROM ticket t " +
                    "LEFT JOIN client c ON t.ID_client = c.ID_client " +
                    "LEFT JOIN cashier cs ON t.ID_cashier = cs.ID_cashier " +
                    "WHERE t.ID_ticket = @id", conn);
                cmd.Parameters.AddWithValue("@id", ticketId);
                using (var r = cmd.ExecuteReader())
                {
                    if (r.Read())
                    {
                        string client = r.IsDBNull(0) ? null : r.GetString(0);
                        string cashier = r.IsDBNull(1) ? null : r.GetString(1);
                        if (client != null && cashier == null)
                            info = $"Приобрёл клиент: {client}";
                        else if (cashier != null && client == null)
                            info = $"Продан кассиром: {cashier}";
                        else
                            info = $"Клиент: {client ?? "—"}\nКассир: {cashier ?? "—"}";
                    }
                }
            }
            MessageBox.Show(info, "Подробнее о билете");
        }

        private void BuyTicketForSession(int sessionId)
        {
            string filmName = "";
            DateTime start = DateTime.MinValue;
            int seatsInHall = 0;
            int occupied = 0;
            using (var conn = new SqlConnection(connectionString))
            {
                conn.Open();
                SqlCommand cmd = new SqlCommand(@"SELECT f.name_film, 
                    ss.start_session, 
                    fh.seats_in_film_hall, 
                    ISNULL((SELECT COUNT(*) 
                FROM ticket 
                WHERE ID_session_schedule = ss.ID_session_schedule), 0) 
                FROM session_schedule ss 
                JOIN film f ON ss.ID_film = f.ID_film 
                JOIN film_hall fh ON ss.ID_film_hall = fh.ID_film_hall 
                WHERE ss.ID_session_schedule = @id", conn);
                cmd.Parameters.AddWithValue("@id", sessionId);
                using (var reader = cmd.ExecuteReader())
                {
                    if (reader.Read())
                    {
                        filmName = reader.GetString(0);
                        start = reader.GetDateTime(1);
                        seatsInHall = reader.GetInt32(2);
                        occupied = reader.GetInt32(3);
                    }
                }
            }

            if (seatsInHall <= occupied)
            {
                MessageBox.Show("Нет свободных мест.");
                return;
            }

            if (_userRole == "администратор")
            {
                var ticketWin = new TicketEditWindow(sessionId: sessionId);
                ticketWin.Owner = this;
                if (ticketWin.ShowDialog() == true)
                {
                    if (_currentTable == "sessions" || _currentTable == "tickets")
                    {
                        LoadData(_currentQuery, txtTableName.Text);
                        ConfigureColumns(_currentTable);
                    }
                }
                return;
            }

            MessageBoxResult result = MessageBox.Show(
                $"Купить билет на фильм \"{filmName}\" в {start:dd.MM.yyyy HH:mm}?",
                "Покупка билета", MessageBoxButton.YesNo, MessageBoxImage.Question);
            if (result == MessageBoxResult.No) return;

            try
            {
                using (var conn = new SqlConnection(connectionString))
                {
                    conn.Open();
                    SqlCommand ins = new SqlCommand(
                        "INSERT INTO ticket (ID_session_schedule, ID_client, ID_cashier) " +
                        "VALUES (@sess, @cli, @cash)", conn);
                    ins.Parameters.AddWithValue("@sess", sessionId);
                    if (_userRole == "клиент")
                    {
                        ins.Parameters.AddWithValue("@cli", _currentPersonId.Value);
                        ins.Parameters.AddWithValue("@cash", DBNull.Value);
                    }
                    else if (_userRole == "кассир")
                    {
                        ins.Parameters.AddWithValue("@cash", _currentPersonId.Value);
                        ins.Parameters.AddWithValue("@cli", DBNull.Value);
                    }
                    ins.ExecuteNonQuery();
                }
                MessageBox.Show("Билет куплен успешно!");
                if (!string.IsNullOrEmpty(_currentQuery))
                {
                    LoadData(_currentQuery, txtTableName.Text);
                    ConfigureColumns(_currentTable);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Ошибка при покупке: " + ex.Message);
            }
        }

        private void EditRow(int id)
        {
            if (_currentTable == "users")
            {
                switch (_currentUserType)
                {
                    case "clients": OpenEditWindow(new ClientEditWindow(id)); break;
                    case "cashiers": OpenEditWindow(new CashierEditWindow(id)); break;
                    case "logins": OpenEditWindow(new LoginEditWindow(id)); break;
                }
                return;
            }

            bool canEdit = _userRole == "администратор" || 
                (_userRole == "кассир" && _currentTable == "tickets");
            if (!canEdit) return;

            switch (_currentTable)
            {
                case "actors": OpenEditWindow(new ActorEditWindow(id)); break;
                case "directors": OpenEditWindow(new DirectorEditWindow(id)); break;
                case "halls": OpenEditWindow(new FilmHallEditWindow(id)); break;
                case "sessions": OpenEditWindow(new SessionEditWindow(id)); break;
                case "clients": OpenEditWindow(new ClientEditWindow(id)); break;
                case "cashiers": OpenEditWindow(new CashierEditWindow(id)); break;
                case "tickets": OpenEditWindow(new TicketEditWindow(id)); break;
                case "logins": OpenEditWindow(new LoginEditWindow(id)); break;
                case "films": OpenEditWindow(new FilmEditWindow(id)); break;
            }
        }

        private void OpenEditWindow(Window window)
        {
            window.Owner = this;
            window.ShowDialog();
            if (_currentTable == "users")
                LoadUsersData(_currentUserType);
            else if (!string.IsNullOrEmpty(_currentQuery))
            {
                LoadData(_currentQuery, txtTableName.Text);
                ConfigureColumns(_currentTable);
            }
        }

        private void BtnViewFilms_Click(object sender, RoutedEventArgs e) => SetTable("films",
    @"SELECT f.ID_film AS ID, 
             f.name_film AS Название, 
             YEAR(f.release_film) AS Год, 
             f.description_film AS Описание 
      FROM film f", "Фильмы");

        private void BtnViewSessions_Click(object sender, RoutedEventArgs e) => SetTable("sessions",
            @"SELECT ss.ID_session_schedule AS ID, 
            f.name_film AS Фильм, 
            ss.ID_film_hall AS Зал, 
            fh.seats_in_film_hall AS Мест, 
            ISNULL(tkt.cnt, 0) AS Занято, 
            CONVERT(NVARCHAR(19), ss.start_session, 120) AS Начало, 
            CONVERT(NVARCHAR(19), ss.end_session, 120) AS Конец, 
            ss.price_ticket AS Цена, 
            CASE WHEN ss.start_session > GETDATE() THEN 'Будет' ELSE 'Прошел' END AS Статус 
        FROM session_schedule ss 
        JOIN film f ON ss.ID_film = f.ID_film 
        JOIN film_hall fh ON ss.ID_film_hall = fh.ID_film_hall 
        LEFT JOIN (SELECT ID_session_schedule, COUNT(*) AS cnt 
            FROM ticket 
            GROUP BY ID_session_schedule) tkt 
        ON ss.ID_session_schedule = tkt.ID_session_schedule",
            "Сеансы");

        private void BtnViewHalls_Click(object sender, RoutedEventArgs e) => SetTable("halls",
            @"SELECT ID_film_hall AS ID, 
             seats_in_film_hall AS Количество_мест 
      FROM film_hall", "Кинозалы");

        private void BtnViewActors_Click(object sender, RoutedEventArgs e) => SetTable("actors",
            @"SELECT ID_actor AS ID, 
             lastname_actor AS Фамилия, 
             name_actor AS Имя, 
             middlename_actor AS Отчество, 
             CONVERT(NVARCHAR(23), birth_date_actor, 121) AS [Дата рождения] 
      FROM actor", "Актёры");

        private void BtnViewDirectors_Click(object sender, RoutedEventArgs e) => SetTable("directors",
            @"SELECT ID_director AS ID, 
             lastname_director AS Фамилия, 
             name_director AS Имя, 
             middlename_director AS Отчество, 
             CONVERT(NVARCHAR(23), birth_date_director, 121) AS [Дата рождения] 
      FROM director", "Режиссёры");

        private void BtnViewClients_Click(object sender, RoutedEventArgs e) => SetTable("clients",
            @"SELECT ID_client AS ID, 
             lastname_client AS Фамилия, 
             name_client AS Имя, 
             middlename_client AS Отчество, 
             login_name AS Логин 
      FROM client", "Клиенты");

        private void BtnViewCashiers_Click(object sender, RoutedEventArgs e) => SetTable("cashiers",
            @"SELECT ID_cashier AS ID, 
             lastname_cashier AS Фамилия, 
             name_cashier AS Имя, 
             middlename_cashier AS Отчество, 
             CONVERT(NVARCHAR(23), date_of_employment_cashier, 121) AS [Дата приема], 
             login_name AS Логин 
      FROM cashier", "Кассиры");

        private void BtnViewTickets_Click(object sender, RoutedEventArgs e)
        {
            string baseQuery = @"SELECT t.ID_ticket AS ID, 
                f.name_film AS Фильм, 
                CONVERT(NVARCHAR(19), ss.start_session, 120) AS [Дата сеанса], 
                fh.ID_film_hall AS [Номер зала],
                CAST(DATEDIFF(MINUTE, ss.start_session, ss.end_session) / 60 AS NVARCHAR) 
                    + 'ч ' + 
                CAST(DATEDIFF(MINUTE, ss.start_session, ss.end_session) % 60 AS NVARCHAR) 
                    + 'мин' AS Длительность,
                ss.price_ticket AS Цена
            FROM ticket t 
            JOIN session_schedule ss ON t.ID_session_schedule = ss.ID_session_schedule 
            JOIN film f ON ss.ID_film = f.ID_film
            JOIN film_hall fh ON ss.ID_film_hall = fh.ID_film_hall";

            if (_userRole == "клиент")
            {
                if (_currentPersonId == null)
                {
                    MessageBox.Show("Ошибка идентификации клиента.");
                    return;
                }
                SetTable("tickets", baseQuery + $" WHERE t.ID_client = {_currentPersonId.Value}",
                    "Мои билеты");
            }
            else
                SetTable("tickets", baseQuery, "Все билеты");
        }

        private void BtnViewLogins_Click(object sender, RoutedEventArgs e) => SetTable("logins",
            @"SELECT id_login AS ID, login_name AS Логин, role AS Роль 
        FROM logins", "Логины");

        private void BtnViewUsers_Click(object sender, RoutedEventArgs e)
        {
            _currentTable = "users";
            txtTableName.Text = "Пользователи";
            cmbUserType.Visibility = Visibility.Visible;
            cmbUserType.Items.Clear();
            cmbUserType.Items.Add("Клиенты");
            cmbUserType.Items.Add("Кассиры");
            cmbUserType.Items.Add("Логины");
            cmbUserType.SelectedIndex = 0;
            LoadUsersData("clients");
            UpdateCrudVisibility();
        }

        private void CmbUserType_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            if (cmbUserType.SelectedItem == null) return;
            string type = cmbUserType.SelectedItem.ToString();
            if (type == "Клиенты") _currentUserType = "clients";
            else if (type == "Кассиры") _currentUserType = "cashiers";
            else if (type == "Логины") _currentUserType = "logins";
            LoadUsersData(_currentUserType);
        }

        private void LoadUsersData(string userType)
        {
            _currentUserType = userType;
            string query = userType switch
            {
                "clients" => @"SELECT ID_client AS ID, 
                                  lastname_client AS Фамилия, 
                                  name_client AS Имя, 
                                  middlename_client AS Отчество, 
                                  login_name AS Логин 
                             FROM client",
                "cashiers" => @"SELECT ID_cashier AS ID, 
                                   lastname_cashier AS Фамилия, 
                                   name_cashier AS Имя, 
                                   middlename_cashier AS Отчество, 
                                   CONVERT(NVARCHAR(23), date_of_employment_cashier, 121) AS [Дата приема], 
                                   login_name AS Логин 
                             FROM cashier",
                "logins" => @"SELECT id_login AS ID, 
                                   login_name AS Логин, 
                                   role AS Роль 
                            FROM logins",
                _ => ""
            };
            LoadData(query, "Пользователи");
            ConfigureColumns("users");
        }

        private void BtnAdd_Click(object sender, RoutedEventArgs e)
        {
            if (_currentTable == "users")
            {
                switch (_currentUserType)
                {
                    case "clients": OpenEditWindow(new ClientEditWindow()); break;
                    case "cashiers": OpenEditWindow(new CashierEditWindow()); break;
                    case "logins": OpenEditWindow(new LoginEditWindow()); break;
                }
                return;
            }

            bool canEdit = _userRole == "администратор" || 
                (_userRole == "кассир" && _currentTable == "tickets");
            if (!canEdit) return;
            if (_userRole == "кассир" && _currentTable == "tickets") return;

            switch (_currentTable)
            {
                case "actors": OpenEditWindow(new ActorEditWindow()); break;
                case "directors": OpenEditWindow(new DirectorEditWindow()); break;
                case "films": OpenEditWindow(new FilmEditWindow()); break;
                case "halls": OpenEditWindow(new FilmHallEditWindow()); break;
                case "sessions": OpenEditWindow(new SessionEditWindow()); break;
                case "cashiers": OpenEditWindow(new CashierEditWindow()); break;
                case "clients": OpenEditWindow(new ClientEditWindow()); break;
                case "tickets": OpenEditWindow(new TicketEditWindow()); break;
                case "logins": OpenEditWindow(new LoginEditWindow()); break;
                default: MessageBox.Show("Выберите таблицу для добавления"); break;
            }
        }

        private void BtnExport_Click(object sender, RoutedEventArgs e)
        {
            if (_originalDataTable == null || _originalDataTable.Rows.Count == 0)
            {
                MessageBox.Show("Нет данных для экспорта");
                return;
            }

            SaveFileDialog sfd = new SaveFileDialog
            {
                Filter = "Excel files (*.xlsx)|*.xlsx",
                FileName = $"{_currentTable}.xlsx"
            };
            if (sfd.ShowDialog() != true) return;

            ExcelApp excelApp = null;
            ExcelWorkbook wb = null;
            try
            {
                excelApp = new ExcelApp();
                wb = excelApp.Workbooks.Add(Type.Missing);
                ExcelWorksheet ws = wb.Sheets[1] as ExcelWorksheet;

                for (int i = 0; i < _originalDataTable.Columns.Count; i++)
                    ws.Cells[1, i + 1] = _originalDataTable.Columns[i].ColumnName;

                for (int i = 0; i < _originalDataTable.Rows.Count; i++)
                    for (int j = 0; j < _originalDataTable.Columns.Count; j++)
                        ws.Cells[i + 2, j + 1] = _originalDataTable.Rows[i][j]?.ToString() ?? "";

                ws.Columns.AutoFit();
                wb.SaveAs(sfd.FileName);
                MessageBox.Show("Экспорт выполнен успешно!");
            }
            catch (Exception ex)
            {
                MessageBox.Show("Ошибка при экспорте: " + ex.Message);
            }
            finally
            {
                if (wb != null)
                {
                    wb.Close(false);
                    System.Runtime.InteropServices.Marshal.ReleaseComObject(wb);
                }
                if (excelApp != null)
                {
                    excelApp.Quit();
                    System.Runtime.InteropServices.Marshal.ReleaseComObject(excelApp);
                }
            }

        }
        private DataGridTemplateColumn CreateDynamicBuyButtonColumn()
        {
            var col = new DataGridTemplateColumn { Header = "", Width = 80 };
            var factory = new FrameworkElementFactory(typeof(Button));
            factory.SetValue(Button.ContentProperty, "Купить");
            factory.SetValue(Button.TagProperty, new Binding("ID"));
            factory.SetValue(Button.WidthProperty, 70.0);
            factory.SetValue(Button.HeightProperty, 26.0);
            factory.SetValue(Button.FontSizeProperty, 12.0);
            factory.SetValue(Button.MarginProperty, new Thickness(2, 0, 2, 0));
            factory.SetValue(Button.PaddingProperty, new Thickness(4, 0, 4, 0));

            var visibilityBinding = new Binding("Статус");
            visibilityBinding.Converter = new StatusToVisibilityConverter();
            factory.SetBinding(Button.VisibilityProperty, visibilityBinding);

            factory.AddHandler(Button.ClickEvent, new RoutedEventHandler((s, e) =>
            {
                Button btn = s as Button;
                if (btn?.Tag == null) return;
                int id = Convert.ToInt32(btn.Tag);
                BuyTicketForSession(id);
            }));

            var template = new DataTemplate();
            template.VisualTree = factory;
            col.CellTemplate = template;
            return col;
        }
        public class StatusToVisibilityConverter : System.Windows.Data.IValueConverter
        {
            public object Convert(object value, Type targetType, object parameter, 
                System.Globalization.CultureInfo culture)
            {
                string status = value as string;
                return status == "Будет" ? Visibility.Visible : Visibility.Collapsed;
            }

            public object ConvertBack(object value, Type targetType, object parameter, 
                System.Globalization.CultureInfo culture)
            {
                throw new NotImplementedException();
            }
        }
        private void BtnLogout_Click(object sender, RoutedEventArgs e)
        {
            new LoginWindow().Show();
            this.Close();
        }
    }
}