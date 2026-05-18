using System;
using System.Windows;
using Microsoft.Data.SqlClient;

namespace FilmStudioPracticApp.Views
{
    public partial class ActorEditWindow : Window
    {
        private readonly int? _actorId;
        private readonly string _connStr = DataAccess.DatabaseContext.ConnectionString;

        public ActorEditWindow(int? actorId = null)
        {
            InitializeComponent();
            _actorId = actorId;
            if (_actorId.HasValue)
                LoadActor();
            else
                BtnDelete.Visibility = Visibility.Collapsed;
        }

        private void LoadActor()
        {
            using (SqlConnection conn = new SqlConnection(_connStr))
            {
                conn.Open();
                string q = "SELECT lastname_actor, " +
                        "name_actor, " +
                        "middlename_actor, " +
                        "birth_date_actor " +
                    "FROM actor " +
                    "WHERE ID_actor=@id";
                SqlCommand cmd = new SqlCommand(q, conn);
                cmd.Parameters.AddWithValue("@id", _actorId);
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
                    if (_actorId.HasValue)
                    {
                        cmd = new SqlCommand(
                            "UPDATE actor " +
                            "SET lastname_actor=@ln, " +
                                "name_actor=@fn, " +
                                "middlename_actor=@mn, " +
                                "birth_date_actor=@bd " +
                            "WHERE ID_actor=@id", conn);
                        cmd.Parameters.AddWithValue("@id", _actorId);
                    }
                    else
                    {
                        cmd = new SqlCommand(
                            "INSERT INTO actor (lastname_actor, " +
                                "name_actor, " +
                                "middlename_actor, " +
                                "birth_date_actor) " +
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
            if (!_actorId.HasValue) return;
            if (MessageBox.Show("Удалить актёра?", "Подтверждение", 
                MessageBoxButton.YesNo) == MessageBoxResult.No) return;

            try
            {
                using (SqlConnection conn = new SqlConnection(_connStr))
                {
                    conn.Open();
                    SqlCommand cmd = new SqlCommand("DELETE FROM actor " +
                        "WHERE ID_actor=@id", conn);
                    cmd.Parameters.AddWithValue("@id", _actorId);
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