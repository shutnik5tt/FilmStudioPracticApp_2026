using System;
using System.Windows;
using Microsoft.Data.SqlClient;

namespace FilmStudioPracticApp.Views
{
    public partial class DirectorEditWindow : Window
    {
        private readonly int? _directorId;
        private readonly string _connStr = DataAccess.DatabaseContext.ConnectionString;

        public DirectorEditWindow(int? directorId = null)
        {
            InitializeComponent();
            _directorId = directorId;
            if (_directorId.HasValue)
                LoadDirector();
            else
                BtnDelete.Visibility = Visibility.Collapsed;
        }

        private void LoadDirector()
        {
            using (SqlConnection conn = new SqlConnection(_connStr))
            {
                conn.Open();
                string q = "SELECT lastname_director, " +
                        "name_director, " +
                        "middlename_director, " +
                        "birth_date_director " +
                    "FROM director " +
                    "WHERE ID_director=@id";
                SqlCommand cmd = new SqlCommand(q, conn);
                cmd.Parameters.AddWithValue("@id", _directorId);
                using (var reader = cmd.ExecuteReader())
                {
                    if (reader.Read())
                    {
                        txtLastName.Text = reader.GetString(0);
                        txtFirstName.Text = reader.GetString(1);
                        txtMiddleName.Text = reader.IsDBNull(2) ? "" : reader.GetString(2);
                        dpBirth.SelectedDate = reader.GetDateTime(3);
                    }
                }
            }
        }

        private void BtnSave_Click(object sender, RoutedEventArgs e)
        {
            if (string.IsNullOrWhiteSpace(txtLastName.Text) ||
                string.IsNullOrWhiteSpace(txtFirstName.Text) ||
                dpBirth.SelectedDate == null)
            {
                MessageBox.Show("Заполните фамилию, имя и дату рождения");
                return;
            }
            try
            {
                using (SqlConnection conn = new SqlConnection(_connStr))
                {
                    conn.Open();
                    SqlCommand cmd;
                    if (_directorId.HasValue)
                    {
                        cmd = new SqlCommand(
                            "UPDATE director " +
                            "SET lastname_director=@ln, " +
                                "name_director=@fn, " +
                                "middlename_director=@mn, " +
                                "birth_date_director=@bd " +
                            "WHERE ID_director=@id", conn);
                        cmd.Parameters.AddWithValue("@id", _directorId);
                    }
                    else
                    {
                        cmd = new SqlCommand(
                            "INSERT INTO director (lastname_director, " +
                                "name_director, " +
                                "middlename_director, " +
                                "birth_date_director) " +
                            "VALUES (@ln, @fn, @mn, @bd)", conn);
                    }
                    cmd.Parameters.AddWithValue("@ln", txtLastName.Text.Trim());
                    cmd.Parameters.AddWithValue("@fn", txtFirstName.Text.Trim());
                    cmd.Parameters.AddWithValue("@mn", string.IsNullOrWhiteSpace(txtMiddleName.Text) ? 
                        DBNull.Value : txtMiddleName.Text.Trim());
                    cmd.Parameters.AddWithValue("@bd", dpBirth.SelectedDate.Value);
                    cmd.ExecuteNonQuery();
                }
                DialogResult = true;
            }
            catch (Exception ex) { MessageBox.Show("Ошибка: " + ex.Message); }
        }

        private void BtnDelete_Click(object sender, RoutedEventArgs e)
        {
            if (!_directorId.HasValue) return;
            if (MessageBox.Show("Удалить режиссёра?", "Подтверждение", 
                MessageBoxButton.YesNo) == MessageBoxResult.No) return;

            try
            {
                using (SqlConnection conn = new SqlConnection(_connStr))
                {
                    conn.Open();
                    SqlCommand cmd = new SqlCommand("DELETE FROM director " +
                        "WHERE ID_director=@id", conn);
                    cmd.Parameters.AddWithValue("@id", _directorId);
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