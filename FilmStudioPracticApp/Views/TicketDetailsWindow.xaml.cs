using System;
using System.Data;
using System.Windows;
using Microsoft.Data.SqlClient;

namespace FilmStudioPracticApp.Views
{
    public partial class TicketDetailsWindow : Window
    {
        private string _connectionString = DataAccess.DatabaseContext.ConnectionString;

        public TicketDetailsWindow(int ticketId)
        {
            InitializeComponent();
            LoadTicketData(ticketId);
        }

        private void LoadTicketData(int ticketId)
        {
            try
            {
                string query = @"
            SELECT t.ID_ticket, f.name_film, ss.start_session, ss.end_session, fh.ID_film_hall, ss.price_ticket
            FROM ticket t
            JOIN session_schedule ss ON t.ID_session_schedule = ss.ID_session_schedule
            JOIN film f ON ss.ID_film = f.ID_film
            JOIN film_hall fh ON ss.ID_film_hall = fh.ID_film_hall
            WHERE t.ID_ticket = @id";

                using (SqlConnection conn = new SqlConnection(_connectionString))
                {
                    conn.Open();
                    SqlCommand cmd = new SqlCommand(query, conn);
                    cmd.Parameters.AddWithValue("@id", ticketId);

                    using (SqlDataReader reader = cmd.ExecuteReader())
                    {
                        if (reader.Read())
                        {
                            txtTicketNumber.Text = reader["ID_ticket"].ToString();
                            txtFilm.Text = reader["name_film"].ToString();

                            DateTime startTime = Convert.ToDateTime(reader["start_session"]);
                            DateTime endTime = Convert.ToDateTime(reader["end_session"]);

                            txtSession.Text = $"{startTime:dd.MM.yyyy} с {startTime:HH:mm} до {endTime:HH:mm}";

                            txtHallNumber.Text = reader["ID_film_hall"].ToString();

                            decimal price = Convert.ToDecimal(reader["price_ticket"]);
                            txtPrice.Text = price.ToString("F2") + " ₽";
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Ошибка загрузки данных билета: " + ex.Message);
                this.Close();
            }
        }
    }
}