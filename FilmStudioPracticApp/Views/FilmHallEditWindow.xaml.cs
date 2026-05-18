using System;
using System.Windows;
using Microsoft.Data.SqlClient;

namespace FilmStudioPracticApp.Views
{
    public partial class FilmHallEditWindow : Window
    {
        private readonly int? _hallId;
        private readonly string _connStr = DataAccess.DatabaseContext.ConnectionString;

        public FilmHallEditWindow(int? hallId = null)
        {
            InitializeComponent();
            _hallId = hallId;
            if (_hallId.HasValue)
                LoadHall();
            else
                BtnDelete.Visibility = Visibility.Collapsed;
        }

        private void LoadHall()
        {
            using (SqlConnection conn = new SqlConnection(_connStr))
            {
                conn.Open();
                SqlCommand cmd = new SqlCommand("SELECT seats_in_film_hall " +
                    "FROM film_hall " +
                    "WHERE ID_film_hall=@id", conn);
                cmd.Parameters.AddWithValue("@id", _hallId);
                txtSeats.Text = cmd.ExecuteScalar().ToString();
            }
        }

        private void BtnSave_Click(object sender, RoutedEventArgs e)
        {
            if (!int.TryParse(txtSeats.Text, out int seats) || seats <= 0)
            {
                MessageBox.Show("Введите положительное число мест");
                return;
            }
            using (SqlConnection conn = new SqlConnection(_connStr))
            {
                conn.Open();
                SqlCommand cmd;
                if (_hallId.HasValue)
                {
                    cmd = new SqlCommand("UPDATE film_hall " +
                        "SET seats_in_film_hall=@s " +
                        "WHERE ID_film_hall=@id", conn);
                    cmd.Parameters.AddWithValue("@id", _hallId);
                }
                else
                    cmd = new SqlCommand("INSERT INTO film_hall (seats_in_film_hall) " +
                        "VALUES (@s)", conn);
                cmd.Parameters.AddWithValue("@s", seats);
                cmd.ExecuteNonQuery();
            }
            DialogResult = true;
        }

        private void BtnDelete_Click(object sender, RoutedEventArgs e)
        {
            if (!_hallId.HasValue) return;
            if (MessageBox.Show("Удалить кинозал?", "Подтверждение", 
                MessageBoxButton.YesNo) == MessageBoxResult.No) return;

            try
            {
                using (SqlConnection conn = new SqlConnection(_connStr))
                {
                    conn.Open();
                    SqlCommand cmd = new SqlCommand("DELETE FROM film_hall " +
                        "WHERE ID_film_hall=@id", conn);
                    cmd.Parameters.AddWithValue("@id", _hallId);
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