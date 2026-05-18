namespace FilmStudioPracticApp.Models
{
    public class SessionSchedule
    {
        public int ID_session_schedule { get; set; }
        public int ID_film { get; set; }
        public int ID_film_hall { get; set; }
        public DateTime start_session { get; set; }
        public DateTime end_session { get; set; }
        public double price_ticket { get; set; }
    }
}