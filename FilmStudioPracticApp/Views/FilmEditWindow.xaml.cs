using System;
using System.Collections.Generic;
using System.Data;
using System.Linq;
using System.Windows;
using System.Windows.Controls;
using Microsoft.Data.SqlClient;

namespace FilmStudioPracticApp.Views
{
    public partial class FilmEditWindow : Window
    {
        private readonly int? _filmId;
        private readonly string _connStr = DataAccess.DatabaseContext.ConnectionString;
        private List<int> _currentActors = new List<int>();
        private List<int> _currentDirectors = new List<int>();

        public FilmEditWindow(int? filmId = null)
        {
            InitializeComponent();
            _filmId = filmId;

            var txtActor = cmbAddActor.Template.FindName(
                "PART_EditableTextBox", cmbAddActor) as TextBox;
            if (txtActor != null)
                txtActor.TextChanged += (s, e) => FilterPersonCombo(
                    cmbAddActor, "actor", "lastname_actor + ' ' + name_actor", "ID_actor");

            var txtDir = cmbAddDirector.Template.FindName(
                "PART_EditableTextBox", cmbAddDirector) as TextBox;
            if (txtDir != null)
                txtDir.TextChanged += (s, e) => FilterPersonCombo(
                    cmbAddDirector, "director", "lastname_director + ' ' + name_director", "ID_director");

            if (_filmId.HasValue)
                LoadFilm();
            else
            {
                FilterPersonCombo(cmbAddActor, 
                    "actor", "lastname_actor + ' ' + name_actor", "ID_actor");
                FilterPersonCombo(cmbAddDirector, 
                    "director", "lastname_director + ' ' + name_director", "ID_director");
                BtnDelete.Visibility = Visibility.Collapsed;
            }
        }

        private void LoadFilm()
        {
            using (SqlConnection conn = new SqlConnection(_connStr))
            {
                conn.Open();
                SqlCommand cmd = new SqlCommand("SELECT name_film, release_film, description_film " +
                    "FROM film " +
                    "WHERE ID_film=@id", conn);
                cmd.Parameters.AddWithValue("@id", _filmId);
                using (var reader = cmd.ExecuteReader())
                {
                    if (reader.Read())
                    {
                        txtName.Text = reader.GetString(0);
                        dpRelease.SelectedDate = reader.GetDateTime(1);
                        txtDesc.Text = reader.IsDBNull(2) ? "" : reader.GetString(2);
                    }
                }

                SqlDataAdapter daA = new SqlDataAdapter(
                    "SELECT a.ID_actor, a.lastname_actor + ' ' + a.name_actor AS Display " +
                    "FROM actor_film af " +
                    "JOIN actor a ON af.ID_actor = a.ID_actor " +
                    "WHERE af.ID_film=@id", conn);
                daA.SelectCommand.Parameters.AddWithValue("@id", _filmId);
                DataTable dtA = new DataTable();
                daA.Fill(dtA);
                lstActors.DisplayMemberPath = "Display";
                lstActors.SelectedValuePath = "ID_actor";
                lstActors.ItemsSource = dtA.DefaultView;
                _currentActors = dtA.AsEnumerable().Select(r => r.Field<int>("ID_actor")).ToList();

                SqlDataAdapter daD = new SqlDataAdapter(
                    "SELECT d.ID_director, d.lastname_director + ' ' + d.name_director AS Display " +
                    "FROM director_film df " +
                    "JOIN director d ON df.ID_director = d.ID_director " +
                    "WHERE df.ID_film=@id", conn);
                daD.SelectCommand.Parameters.AddWithValue("@id", _filmId);
                DataTable dtD = new DataTable();
                daD.Fill(dtD);
                lstDirectors.DisplayMemberPath = "Display";
                lstDirectors.SelectedValuePath = "ID_director";
                lstDirectors.ItemsSource = dtD.DefaultView;
                _currentDirectors = dtD.AsEnumerable().Select(r => r.Field<int>("ID_director")).ToList();

                LoadFullPersonsList(cmbAddActor, 
                    "actor", "lastname_actor + ' ' + name_actor", "ID_actor");
                LoadFullPersonsList(cmbAddDirector, 
                    "director", "lastname_director + ' ' + name_director", "ID_director");
            }
        }

        private void LoadFullPersonsList(ComboBox combo, string table, string displayExpr, string idCol)
        {
            using (SqlConnection conn = new SqlConnection(_connStr))
            {
                conn.Open();
                string q = $"SELECT {idCol}, {displayExpr} AS Display FROM {table}";
                SqlDataAdapter da = new SqlDataAdapter(q, conn);
                DataTable dt = new DataTable();
                da.Fill(dt);
                combo.ItemsSource = dt.DefaultView;
                combo.DisplayMemberPath = "Display";
                combo.SelectedValuePath = idCol;
            }
        }

        private void FilterPersonCombo(ComboBox combo, string table, string displayExpr, string idCol)
        {
            string f = combo.Text ?? "";
            object sel = combo.SelectedValue;
            using (SqlConnection conn = new SqlConnection(_connStr))
            {
                conn.Open();
                string q = $"SELECT {idCol}, {displayExpr} AS Display FROM {table}";
                if (!string.IsNullOrWhiteSpace(f))
                    q += $" WHERE {displayExpr} LIKE '%'+@f+'%'";
                SqlDataAdapter da = new SqlDataAdapter(q, conn);
                if (!string.IsNullOrWhiteSpace(f))
                    da.SelectCommand.Parameters.AddWithValue("@f", f);
                DataTable dt = new DataTable();
                da.Fill(dt);
                combo.ItemsSource = dt.DefaultView;
                combo.DisplayMemberPath = "Display";
                combo.SelectedValuePath = idCol;
                combo.SelectedValue = sel;
            }
        }

        private void AddActor_Click(object sender, RoutedEventArgs e)
        {
            if (cmbAddActor.SelectedValue == null) return;
            int newId = (int)cmbAddActor.SelectedValue;
            if (_currentActors.Contains(newId))
            {
                MessageBox.Show("Этот актёр уже добавлен");
                return;
            }
            _currentActors.Add(newId);
            RefreshActorsList();
            cmbAddActor.Text = "";
        }

        private void RemoveActor_Click(object sender, RoutedEventArgs e)
        {
            if (lstActors.SelectedItem == null) return;
            DataRowView row = (DataRowView)lstActors.SelectedItem;
            int actorId = (int)row["ID_actor"];
            _currentActors.Remove(actorId);
            RefreshActorsList();
        }

        private void AddDirector_Click(object sender, RoutedEventArgs e)
        {
            if (cmbAddDirector.SelectedValue == null) return;
            int newId = (int)cmbAddDirector.SelectedValue;
            if (_currentDirectors.Contains(newId))
            {
                MessageBox.Show("Этот режиссёр уже добавлен");
                return;
            }
            _currentDirectors.Add(newId);
            RefreshDirectorsList();
            cmbAddDirector.Text = "";
        }

        private void RemoveDirector_Click(object sender, RoutedEventArgs e)
        {
            if (lstDirectors.SelectedItem == null) return;
            DataRowView row = (DataRowView)lstDirectors.SelectedItem;
            int dirId = (int)row["ID_director"];
            _currentDirectors.Remove(dirId);
            RefreshDirectorsList();
        }

        private void RefreshActorsList()
        {
            if (_currentActors.Count == 0)
            {
                lstActors.ItemsSource = null;
                return;
            }
            using (SqlConnection conn = new SqlConnection(_connStr))
            {
                conn.Open();
                string ids = string.Join(",", _currentActors);
                SqlDataAdapter da = new SqlDataAdapter(
                    $"SELECT ID_actor, lastname_actor + ' ' + name_actor AS Display " +
                    $"FROM actor " +
                    $"WHERE ID_actor IN ({ids})", conn);
                DataTable dt = new DataTable();
                da.Fill(dt);
                lstActors.ItemsSource = dt.DefaultView;
            }
        }

        private void RefreshDirectorsList()
        {
            if (_currentDirectors.Count == 0)
            {
                lstDirectors.ItemsSource = null;
                return;
            }
            using (SqlConnection conn = new SqlConnection(_connStr))
            {
                conn.Open();
                string ids = string.Join(",", _currentDirectors);
                SqlDataAdapter da = new SqlDataAdapter(
                    $"SELECT ID_director, lastname_director + ' ' + name_director AS Display " +
                    $"FROM director " +
                    $"WHERE ID_director IN ({ids})", conn);
                DataTable dt = new DataTable();
                da.Fill(dt);
                lstDirectors.ItemsSource = dt.DefaultView;
            }
        }

        private void BtnSave_Click(object sender, RoutedEventArgs e)
        {
            if (string.IsNullOrWhiteSpace(txtName.Text) || dpRelease.SelectedDate == null)
            {
                MessageBox.Show("Название и дата выхода обязательны");
                return;
            }
            using (SqlConnection conn = new SqlConnection(_connStr))
            {
                conn.Open();
                SqlTransaction trans = conn.BeginTransaction();
                try
                {
                    int filmId;
                    if (_filmId.HasValue)
                    {
                        filmId = _filmId.Value;
                        SqlCommand upd = new SqlCommand(
                            "UPDATE film " +
                            "SET name_film=@n, release_film=@r, description_film=@d " +
                            "WHERE ID_film=@id", conn, trans);
                        upd.Parameters.AddWithValue("@id", filmId);
                        upd.Parameters.AddWithValue("@n", txtName.Text.Trim());
                        upd.Parameters.AddWithValue("@r", dpRelease.SelectedDate.Value);
                        upd.Parameters.AddWithValue("@d", string.IsNullOrWhiteSpace(txtDesc.Text) ? 
                            DBNull.Value : txtDesc.Text.Trim());
                        upd.ExecuteNonQuery();
                    }
                    else
                    {
                        SqlCommand ins = new SqlCommand(
                            "INSERT INTO film (name_film, release_film, description_film) " +
                            "VALUES (@n, @r, @d); " +
                            "SELECT SCOPE_IDENTITY();", conn, trans);
                        ins.Parameters.AddWithValue("@n", txtName.Text.Trim());
                        ins.Parameters.AddWithValue("@r", dpRelease.SelectedDate.Value);
                        ins.Parameters.AddWithValue("@d", string.IsNullOrWhiteSpace(txtDesc.Text) ? 
                            DBNull.Value : txtDesc.Text.Trim());
                        filmId = Convert.ToInt32(ins.ExecuteScalar());
                    }

                    new SqlCommand("DELETE FROM actor_film " +
                        "WHERE ID_film=@fid", conn, trans)
                    { Parameters = { new SqlParameter("@fid", filmId) } }.ExecuteNonQuery();
                    foreach (int actorId in _currentActors)
                        new SqlCommand("INSERT INTO actor_film (ID_actor, ID_film) " +
                            "VALUES (@aid, @fid)", conn, trans)
                        {
                            Parameters = { new SqlParameter("@aid", actorId), new SqlParameter("@fid", filmId) }
                        }.ExecuteNonQuery();

                    new SqlCommand("DELETE FROM director_film " +
                        "WHERE ID_film=@fid", conn, trans)
                    { Parameters = { new SqlParameter("@fid", filmId) } }.ExecuteNonQuery();
                    foreach (int dirId in _currentDirectors)
                        new SqlCommand("INSERT INTO director_film (ID_director, ID_film) " +
                            "VALUES (@did, @fid)", conn, trans)
                        {
                            Parameters = { new SqlParameter("@did", dirId), new SqlParameter("@fid", filmId) }
                        }.ExecuteNonQuery();

                    trans.Commit();
                    DialogResult = true;
                }
                catch (Exception ex)
                {
                    trans.Rollback();
                    MessageBox.Show("Ошибка сохранения: " + ex.Message);
                }
            }
        }

        private void BtnDelete_Click(object sender, RoutedEventArgs e)
        {
            if (!_filmId.HasValue) return;
            if (MessageBox.Show("Удалить фильм?", "Подтверждение", 
                MessageBoxButton.YesNo) == MessageBoxResult.No) return;

            using (SqlConnection conn = new SqlConnection(_connStr))
            {
                conn.Open();
                SqlTransaction trans = conn.BeginTransaction();
                try
                {
                    new SqlCommand("DELETE FROM actor_film WHERE ID_film=@id", conn, trans)
                    { Parameters = { new SqlParameter("@id", _filmId) } }.ExecuteNonQuery();
                    new SqlCommand("DELETE FROM director_film WHERE ID_film=@id", conn, trans)
                    { Parameters = { new SqlParameter("@id", _filmId) } }.ExecuteNonQuery();
                    new SqlCommand("DELETE FROM film WHERE ID_film=@id", conn, trans)
                    { Parameters = { new SqlParameter("@id", _filmId) } }.ExecuteNonQuery();

                    trans.Commit();
                    DialogResult = true;
                }
                catch (Exception ex)
                {
                    trans.Rollback();
                    MessageBox.Show("Ошибка удаления: " + ex.Message);
                }
            }
        }
    }
}